# ONEIROI 선용품: 노부마린 견적(SGD)을 중심으로 그룹별 시트 + 타사 단가만 병기
# 사용: python3 -I report_nobu.py <노부 견적 xlsx(변환본)> <3사 비교표 xlsx(12/14, 옥슨·한일후지·ACE-RMS)> <출력 xlsx>
import sys, re, os, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import match3
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.properties import PageSetupProperties
src = openpyxl.load_workbook(sys.argv[1], data_only=True).active
RATE = 1030  # SGD→KRW 시장환율 근사(2026-12-22 전후) (요약 시트 노란 칸에서 수정)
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

# ---- 타사 단가(원): 3사 비교표(12/14)를 IMPA·품명으로 대응. o=옥슨, h=한일후지, r=ACE-RMS ----
items = match3.load3(sys.argv[2]); match3.match(depts, items)
def one(dkey, no):
    hit = [x for dp in depts if match(dp['name'], dkey) for x in dp['rows'] if x['no'] == no]
    assert len(hit) == 1, (dkey, no, len(hit))
    return hit[0]
# 잘못 붙는 대응 해제 (고무매트 ≠ 절연테이프)
x = one('ELECTRICAL', '41'); x['m']['used'] = False; del x['m']

# 단위·입수가 다른 품목: mult=노부 단위로 환산하는 배수, nc=최저가 비교에서 빼는 업체(n=노부)
OV = {}
def ov(dkey, no, mult=None, nc='', note=''): OV[id(one(dkey, no))] = (mult or {}, nc, note)
ov('DECK', '35', dict(h=100, r=100), note='1BOX=100개 기준 환산(한일·ACE는 개당)')
ov('DECK', '54', dict(o=40, h=40, r=40), note='40매 PKT 기준 환산(3사는 매당, 규격 차이 가능)')
ov('CARGO CONSUMABLES', '7', dict(h=10, r=10), note='10 tube PKT 기준 환산(한일·ACE는 개당)')
ov('ELECTRICAL', '21', nc='nohr', note='⚠ 길이 단위 불명: 노부 100m ROLL / 옥슨은 1m 단가로 보임 / 한일·ACE 10m COIL 표기')
ov('ELECTRICAL', '22', nc='nohr', note='⚠ 길이 단위 불명: 노부 100m ROLL / 옥슨은 1m 단가로 보임 / 한일·ACE 10m COIL 표기')
ov('LSA', '19', dict(h=0.5, r=0.5), note='1kg 기준 환산(한일·ACE는 2kg 단가)')
ov('LSA', '29', nc='h', note='한일후지는 10g×8개 세트 / 노부는 330g 제안')
ov('LSA', '31', dict(o=10, r=10), note='10개 PKT 기준 환산(옥슨·ACE는 낱개)')
ov('PPE', '13', dict(o=2, h=0.4, r=0.4), note='20매 기준 환산 / 노부는 3M 8210 제안(요청 8822)')
ov('ENGINE // IOB-ONR-26-1208-11', '3', dict(h=100, r=100), note='1BOX=100개 기준 환산(한일·ACE는 개당)')
for n_ in ('13', '14', '15', '16'):
    ov('ENGINE // IOB-ONR-26-1208-3', n_, nc='hr', note='한일·ACE 단위(kg/coil) 확인 — 노부·옥슨은 m 단가')
ov('ENGINE // IOB-ONR-26-1208-3', '91', nc='r', note='ACE는 매당 단가·규격 다름 / 옥슨·한일 50매, 노부 40매 PKT')
ov('ENGINE // IOB-ONR-26-1208-3', '99', dict(r=2), note='200매 BOX 기준 환산(ACE는 100매) / 규격·중량 다름')
ov('GALLEY //', '3', dict(o=50, h=50, r=50), note='50개 PKT 기준 환산')
ov('GALLEY //', '4', dict(o=50, h=50, r=50), note='50개 PKT 기준 환산')
ov('GALLEY //', '9', dict(o=50, h=50, r=50), note='50매 PKT 기준 환산')
ov('GALLEY //', '11', nc='nohr', note='⚠ 입수 상이: 노부 100매×60PKT / 옥슨 2,000매 BOX / 한일·ACE는 PKT 단가')
ov('GALLEY //', '29', dict(o=2, h=2, r=2), note='2매 PKT 기준 환산')
ov('GALLEY //', '31', dict(h=10, r=10), note='1kg×10 BOX 기준 환산(한일·ACE는 PKT 단가)')
ov('GALLEY //', '33', dict(h=0.2), note='한일은 1L×5 세트 → 1병 환산 / ACE는 1.95L')
ov('GALLEY //', '42', nc='hr', note='⚠ 입수 상이: 한일·ACE는 소형 BOX 1개 단가')
for n_ in ('44', '45', '46'):
    ov('GALLEY //', n_, nc='n', note='⚠ 노부는 방염 아닌 제품 제안(NON FLAME RETARDANT) — 최저가에서 제외')
ov('GALLEY //', '56', dict(o=100, h=100, r=100/24), note='100롤 BOX 기준 환산')
ov("GALLEY ADD'L", '44', nc='h', note='한일후지는 3 PAN (요청 5 PAN) / ACE는 수제작')
ov("GALLEY ADD'L", '45', nc='r', note='ACE는 전동 수제작 / 노부·옥슨은 수동식')
ov('DECK', '52', dict(o=0.1), note='1kg 기준 환산(옥슨은 10kg BAG 단가)')
ov('GALLEY //', '8', dict(h=0.1), note='1m 기준 환산(한일후지는 10m ROLL 단가)')
ov('ELECTRICAL', '20', nc='h', note='한일후지는 BOX(500ml×20병) 단가')
ov('LIFEBOAT', '1', note='참고: 12/03 RMS 견적은 64,600원')
ov('LIFEBOAT', '2', note='참고: 12/03 RMS 견적은 96,900원(YUQIN YQ-50F) / 노부는 RITCHIE B81')

n_cmp = {k: 0 for k in 'ohr'}
for d in depts:
    for x in d['rows']:
        y = x.get('m'); mult, nc, note = OV.get(id(x), ({}, '', ''))
        x['oth'] = {}; x['conv'] = set(mult); x['nc'] = nc
        memo = [note] if note else []
        if y:
            for k in 'ohr':
                if y['up'][k] is not None:
                    x['oth'][k] = round(y['up'][k]*mult.get(k, 1)); n_cmp[k] += 1
            if x['qty'] != y['qty'] and not mult: memo.append(f"3사 견적 수량 {y['qty']:g} {y['unit']}")
            m3 = ' / '.join(t for t in (p.strip() for p in y['memo'].split(' / ')) if t and '업체 간' not in t)
            if m3 and not note: memo.append('3사표: ' + m3)
        vals = [v for k, v in x['oth'].items() if k not in nc]
        if x['price'] and 'n' not in nc: vals.append(x['price']*RATE)
        if len(vals) > 1 and min(vals) > 0 and max(vals)/min(vals) >= 3: memo.append('⚠ 단가차 3배 이상: 사양·단위 확인')
        x['memo'] = ' / '.join(memo)

wb = openpyxl.Workbook(); S = wb.active; S.title = '요약'
def cell(ws, r, c, v=None, b=False, sz=10, al='left', fill=None, fmt=None, border=True, color=None, wrap=True, it=False):
    x = ws.cell(r, c, v); x.font = Font(name=F, bold=b, size=sz, color=color, italic=it)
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
GREEN = PatternFill('solid', bgColor='C6EFCE', fgColor='C6EFCE')
RC = "요약!$C$4"
HD = ['No', 'IMPA', '품명', '수량', '단위', '노부마린\n단가 SGD', '노부마린\n금액 SGD', '노부마린\n단가(원)', '옥슨\n단가(원)', '한일후지\n단가(원)', 'ACE-RMS\n단가(원)', '비고 (확인사항 · 노부 제안)']
W = [5, 10, 56, 7, 6, 11, 12, 11, 10, 10, 10, 66]
NOTE = '초록 = 최저 · 파랑 = 노부 단위로 환산한 값 · 회색 기울임 = 단위·사양이 달라 비교 제외'
info = []
for title, ds in groups:
    ws = wb.create_sheet(title); page(ws)
    for i, w in enumerate(W): ws.column_dimensions['ABCDEFGHIJKL'[i]].width = w
    for c in 'MNOPQRST': ws.column_dimensions[c].hidden = True   # 계산용: M~P 비교대상 단가, Q~T 4사 공통 금액
    cell(ws, 1, 1, f'ONEIROI  {title[3:]} — 노부마린 견적 기준', True, 13, border=False, wrap=False)
    l = cell(ws, 1, 12, '← 요약으로', border=False, al='right', color='0563C1'); l.hyperlink = "#'요약'!A1"
    cell(ws, 2, 1, NOTE, sz=9, border=False, wrap=False, color='595959')
    for i, h in enumerate(HD): cell(ws, 3, i+1, h, True, al='center', fill=HEAD)
    ws.row_dimensions[3].height = 30; ws.freeze_panes = 'D4'; ws.print_title_rows = '3:3'
    r = 4; subs = []; n = 0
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
            off = 'n' in x['nc']
            cell(ws, r, 8, f'=IF(ISNUMBER(F{r}),ROUND(F{r}*{RC},0),"")', al='right', fmt='#,##0', fill=NOBU, color='808080' if off else None, it=off)
            for j, k in enumerate('ohr'):
                off = k in x['nc']
                cell(ws, r, 9+j, x['oth'].get(k), al='right', fmt='#,##0', it=off, color='808080' if off else ('1F4ED8' if k in x['conv'] else None))
            for j, k in enumerate('nohr'):
                if k not in x['nc']: ws.cell(r, 13+j, f'=IF(ISNUMBER({"HIJK"[j]}{r}),{"HIJK"[j]}{r},"")')
                ws.cell(r, 17+j, f'=IF(AND(COUNT($M{r}:$P{r})=4,ISNUMBER($D{r})),$D{r}*{"MNOP"[j]}{r},"")')
            memo = ' / '.join(t for t in (x['memo'], x['note']) if t)
            if x['price'] is None: memo = ' / '.join(t for t in ('노부 단가 없음', memo) if t)
            cell(ws, r, 12, memo or None, sz=9)
            lines = max(1, -(-len(x['name'])//56), -(-len(memo)//68))
            ws.row_dimensions[r].height = 14.5*lines + 2
            r += 1
        cell(ws, r, 3, '소계', True, al='right'); cell(ws, r, 7, f'=SUM(G{start}:G{r-1})', True, al='right', fmt='#,##0.00')
        subs.append(f'G{r}'); r += 2
    ws.conditional_formatting.add(f'H4:K{r}', FormulaRule(formula=['AND(ISNUMBER(M4),COUNT($M4:$P4)>1,M4=MIN($M4:$P4))'], fill=GREEN))
    info.append((title, n, subs, r, sum(d['sub'] or 0 for d in ds)))

# ---- 노부 미견적 (3사 비교표에는 있는데 노부 견적에 없는 품목) ----
left = [y for y in items if not y['used']]
U = wb.create_sheet('12 노부 미견적'); page(U)
for c, w in zip('ABCDEFGHI', [12, 10, 62, 7, 6, 11, 11, 11, 56]): U.column_dimensions[c].width = w
cell(U, 1, 1, 'ONEIROI  3사는 견적했는데 노부마린 견적에 없는 품목', True, 13, border=False, wrap=False)
cell(U, 2, 1, '수량·단위는 3사 비교표(12/14) 기준 · 초록 = 3사 중 최저', sz=9, border=False, wrap=False, color='595959')
for i, h in enumerate(['분류', 'IMPA', '품명', '수량', '단위', '옥슨\n단가(원)', '한일후지\n단가(원)', 'ACE-RMS\n단가(원)', '비고']): cell(U, 3, i+1, h, True, al='center', fill=HEAD)
U.row_dimensions[3].height = 30; U.freeze_panes = 'D4'; U.print_title_rows = '3:3'
r = 4
for y in left:
    for c, v, al, fmt in ((1, y['sheet'], 'left', None), (2, y['code'], 'center', None), (3, y['name'], 'left', None), (4, y['qty'], 'center', '#,##0'), (5, y['unit'], 'center', None),
                          (6, y['up']['o'], 'right', '#,##0'), (7, y['up']['h'], 'right', '#,##0'), (8, y['up']['r'], 'right', '#,##0'), (9, y['memo'] or None, 'left', None)):
        cell(U, r, c, v, al=al, fmt=fmt, sz=9)
    U.row_dimensions[r].height = 13*max(1, -(-len(y['name'])//68), -(-len(y['memo'])//60)) + 2
    r += 1
for i_, y in enumerate(left):
    v_ = [p for p in y['up'].values() if p is not None]
    if y['cmp'] != '제외' and len(v_) > 1:
        for c_, k_ in zip((6, 7, 8), 'ohr'):
            if y['up'][k_] == min(v_): U.cell(4+i_, c_).fill = PatternFill('solid', fgColor='C6EFCE')

# ---- 요약 ----
page(S)
for c, w in zip('ABCDEFGHI', [22, 14, 16, 16, 15, 15, 15, 15, 15]): S.column_dimensions[c].width = w
cell(S, 1, 1, 'ONEIROI 선용품 — 노부마린 중심 비교 (옥슨 · 한일후지 · ACE-RMS)', True, 14, border=False, wrap=False)
cell(S, 2, 1, '노부 2026-12-24 (SGD) · 3사 비교표 2026-12-14 (원) · ETA 12/31 · 수량은 노부마린 기준', border=False, wrap=False)
cell(S, 4, 2, 'SGD → 원 환율', True, al='right'); cell(S, 4, 3, RATE, True, al='right', fill='FFFF00', fmt='#,##0')
cell(S, 4, 4, '← 12/22 전후 시장환율 근사, 수정 가능', sz=9, border=False, wrap=False, color='595959')
cell(S, 6, 1, '① 4사 모두 같은 조건으로 견적한 품목만 비교 (노부 수량 × 단가, 원)', True, 11, border=False, wrap=False)
for i, h in enumerate(['그룹 (바로가기)', '전체 품목', '4사 공통 품목', '노부마린', '옥슨', '한일후지', 'ACE-RMS']): cell(S, 7, i+1, h, True, al='center', fill=HEAD)
r = 8
for title, n, subs, last, sub in info:
    x = cell(S, r, 1, title, color='0563C1'); x.hyperlink = f"#'{title}'!A1"
    cell(S, r, 2, n, al='center'); q = f"'{title}'!"
    cell(S, r, 3, f'=COUNT({q}Q4:Q{last})', al='center')
    for j, col in enumerate('QRST'):
        cell(S, r, 4+j, f'=IF(C{r}>0,SUM({q}{col}4:{col}{last}),"-")', al='right', fmt='#,##0', fill=NOBU if j == 0 else None)
    r += 1
cell(S, r, 1, '합계', True, fill=GRAY)
for c, L in zip(range(2, 8), 'BCDEFG'): cell(S, r, c, f'=SUM({L}8:{L}{r-1})', True, al='center' if c < 4 else 'right', fill=GRAY, fmt='#,##0')
S.conditional_formatting.add(f'D8:G{r}', FormulaRule(formula=['AND(ISNUMBER(D8),D8=MIN($D8:$G8))'], fill=GREEN))
r += 2
cell(S, r, 1, '② 노부마린 견적 총액', True, 11, border=False, wrap=False); r += 1
allsub = '+'.join(f"'{t}'!{p}" for t, _, subs, _, _ in info for p in subs)
cell(S, r, 1, 'SGD (NETT)'); cell(S, r, 2, f'={allsub}', al='right', fmt='#,##0.00'); r += 1
cell(S, r, 1, '원화 환산'); cell(S, r, 2, f'=ROUND(B{r-1}*$C$4,0)', al='right', fmt='#,##0'); r += 2
cell(S, r, 1, '③ 거래 조건', True, 11, border=False, wrap=False); r += 1
for row in [['조건', '노부마린', '', '옥슨', '', '한일후지', '', 'ACE-RMS', ''],
            ['견적일', '12-24', '', '12-09', '', '12-08', '', '12-12 (기관·LSA 12-14)', ''],
            ['유효기간', '표기 없음', '', '20일 → 12/29까지', '', '표기 없음', '', '1/9 · 1/11까지', ''],
            ['결제', '표기 없음', '', '납품 후 1개월(일부 3개월)', '', '표기 없음', '', '선결제', ''],
            ['인도', '본선 공급(보트비 별도 1LOT)', '', '부산 EX-WORKS', '', '표기 없음', '', '여수 (운송·통선비 별도 가능)', '']]:
    for c in range(1, 10):
        cell(S, r, c, row[c-1] or None, b=row[0] == '조건', al='center', fill=HEAD if row[0] == '조건' else None, sz=9)
    for c in (2, 4, 6, 8): S.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c+1)
    S.row_dimensions[r].height = 26; r += 1
r += 1
cell(S, r, 1, '④ 발주 전 확인할 것', True, 11, border=False, wrap=False); r += 1
for t in ['옥슨 견적 유효기간이 12/29까지 — 발주 여부 먼저 결정 필요',
          '인도 장소가 다름: 노부는 싱가포르 본선 공급으로 보임, 옥슨·ACE는 국내 인도 → 운송비가 빠진 단가 비교',
          '노부의 침구류(시트·베개·베개커버)는 방염 아닌 제품 제안 — 방염 요청 품목',
          f'3사는 견적했는데 노부에 없는 품목 {len(left)}개 → [12 노부 미견적] 시트 (문구·카트리지·공구 등)',
          '노부 원본의 ENGINE(1208-3) 소계 SGD 2,693.80은 1~30번이 빠진 값 — 실제 3,019.95 (NETT 72,339.10은 맞음)',
          '노부 단가 없음: Survitec 부품(직접 수배), Worm gear 40:1·50:1, 무선 VHF TR30(직접 수배), Boatage',
          '수량 재확인 요청(노부): Mop, Jet chisel needle, Silica gel, Safety match, Bamboo skewer, Toilet paper']:
    cell(S, r, 1, '· ' + t, border=False, wrap=False); r += 1
wb.save(sys.argv[3])
tot = sum(i[4] for i in info); calc = sum((x['qty'] or 0)*(x['price'] or 0) for d in depts for x in d['rows'])
print('items', sum(i[1] for i in info), 'dept subtotal', round(tot, 2), 'qty*price', round(calc, 2))
print('matched', sum('m' in x for d in depts for x in d['rows']), 'prices', n_cmp, 'not in nobu', len(left))
