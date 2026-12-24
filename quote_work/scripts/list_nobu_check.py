# 노부마린 견적서 양식 그대로 복사해 확인 대상 품목만 남긴 시트 3장 추가 (원본 시트는 손대지 않음)
# 사용: python3 -I list_nobu_check.py <노부 원본 xls> <노부 변환본 xlsx> <3사 비교표 xlsx> <출력 xlsx> [배수]
# 배수를 주면 노부 송부용(영문, 타사 정보 없음) 가격 재확인 시트 1장만 만든다
# 'vessel'을 주면 본선 문의용(영문, 단가 없음) 수량·코멘트 확인 시트 1장만 만든다
import sys, os, time, subprocess, tempfile, re, openpyxl
import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.table import BorderLine2, CellRangeAddress

XLS, CONV, THREE, OUT = [os.path.abspath(p) for p in sys.argv[1:5]]
HERE = os.path.dirname(os.path.abspath(__file__))
# 대응·단위환산 결과는 report_nobu.py의 계산부를 그대로 사용
code = open(os.path.join(HERE, 'report_nobu.py'), encoding='utf-8').read()
g = {'__file__': os.path.join(HERE, 'report_nobu.py'), '__name__': 'calc'}
ARG = sys.argv[5] if len(sys.argv) > 5 else None
VESSEL = ARG == 'vessel'
FACTOR = float(ARG) if ARG and not VESSEL else None
SEND = bool(FACTOR) or VESSEL          # 외부 송부용(시트 1장)
sys.argv = ['report_nobu.py', CONV, THREE, os.devnull]
exec(code[:code.index('wb = openpyxl.Workbook()')], g)
depts, match, RATE = g['depts'], g['match'], g['RATE']

# 원본 행번호 붙이기
src = openpyxl.load_workbook(CONV, data_only=True).active
it = iter([x for d in depts for x in d['rows']]); di = iter(depts); cur = None; blank = set()
for r in range(1, src.max_row + 1):
    a, d = src.cell(r, 1).value, src.cell(r, 4).value
    if not any(src.cell(r, c).value not in (None, '') for c in range(1, 9)): blank.add(r)
    if r < 10: continue
    if str(a or '').startswith('DEPT'): cur = next(di); cur['row'] = r; continue
    if cur is None or not str(d or '').strip() or str(d).strip().startswith('For Viking'): continue
    next(it)['row'] = r
assert next(it, None) is None

def one(dkey, no):
    hit = [x for dp in depts if match(dp['name'], dkey) for x in dp['rows'] if x['no'] == no]
    assert len(hit) == 1, (dkey, no, len(hit))
    return hit[0]
def others(x): return {k: v for k, v in x['oth'].items() if k not in x['nc']}
def prices(x): return [round(x['price']*RATE) if x['price'] else None] + [x['oth'].get(k) for k in 'ohr']

# ① 노부 단가가 타사 최저의 3배 이상
L1 = []
for d in depts:
    for x in d['rows']:
        v = sorted(others(x).values())
        if not x['price'] or not v or 'n' in x['nc'] or x['price']*RATE < 3*v[0]: continue
        a = x['price']*RATE; mid = v[len(v)//2] if len(v) % 2 else (v[len(v)//2-1] + v[len(v)//2]) / 2
        kind = '타사 대부분보다 3배↑' if a >= 3*mid else '타사 최저와만 3배↑'
        L1.append((x, prices(x) + [round(a/v[0], 1), round((a - v[0])*x['qty']), ' / '.join(t for t in (kind, g['OV'].get(id(x), ({}, '', ''))[2]) if t)]))

# ② 이름이 같은데 노부만 가격차가 큰 묶음
L2 = []
for dkey, nos, why in [
    ('DECK', ('59', '60'), '노부 73.00 ↔ 6.95 SGD (10.5배). 타사는 두 품목 가격이 비슷함 — 노부에 확인'),
    ('DECK', ('33', '34'), '노부 30.50 ↔ 9.50 SGD (3.2배). 타사 가격차는 업체마다 다름 — 33번은 1000CC 제안'),
    ('ENGINE // IOB-ONR-26-1208-3', ('79', '80'), '노부 23.50 ↔ 41.25 SGD (1.8배). 타사는 두 품목이 거의 같은 값'),
    ('ELECTRICAL', ('9', '10'), '노부 215 ↔ 106 SGD (2배). No.1(890개)·No.2(450개)로 규격이 다름 — 참고')]:
    for no in nos:
        x = one(dkey, no); L2.append((x, prices(x) + [why]))

# ③ 수량 조정·확인 (권장 = 노부 단위 기준, None = 먼저 확인 필요)
QTY = [('DECK', '1', None, '노부가 수량 재확인 요청 (3사 견적도 50)'),
 ('DECK', '5', 4, '3사 견적은 4 COIL'), ('DECK', '6', 4, '3사 견적은 4 COIL'), ('DECK', '8', 4, '3사 견적은 4 COIL'),
 ('DECK', '22', 150, '3사 견적은 150개'), ('DECK', '23', 20, '3사 견적은 20개'), ('DECK', '24', 20, '3사 견적은 20개'),
 ('DECK', '35', 5, '1BOX=100개, 3사 견적 500개 / 노부도 수량 재확인 요청'), ('DECK', '42', 5, '3사 견적은 5개'),
 ('DECK', '45', 10, '3사 견적은 10개'), ('DECK', '50', 50, '3사 견적은 50개'),
 ('DECK', '54', 38, '노부 40매 PKT → 13PKT는 520매, 3사 견적 1,500매'), ('DECK', '55', 1000, '3사 견적은 1,000매'),
 ('DECK', '58', 5, '3사 견적은 5개'),
 ('LSA', '6', 3, '3사 견적은 3 SET (노부 6)'),
 ('PPE', '13', 5, '노부 20매 BOX → 10PKT는 200매, 3사 견적 100매'),
 ('ELECTRICAL', '9', None, '기관 CIRCLIP KIT(101번)와 중복인지 확인 (한일·ACE는 수량 0)'),
 ('ELECTRICAL', '10', None, '중복 여부 확인 (한일·ACE는 수량 0, 옥슨 1SET)'),
 ('ENGINE // IOB-ONR-26-1208-11', '3', None, '노부가 수량 재확인 요청 (1BOX=100개, 3사 100개)'),
 ('ENGINE // IOB-ONR-26-1208-3', '100', None, '노부 MOQ 5개 / 3사 견적은 1개'),
 ('GALLEY //', '11', None, '입수 상이: 노부 100매×60PKT=6,000매 / 3사 15PKT'),
 ('GALLEY //', '15', 15, '3사 견적 15개 (옥슨은 짝수 판매 16)'),
 ('GALLEY //', '17', None, '노부가 수량 재확인 요청 (노부 180갑×5PKT/BOX)'),
 ('GALLEY //', '28', None, '노부가 수량 재확인 요청 (100개입 제안)'),
 ('GALLEY //', '30', 100, '3사 견적은 100병 (옥슨 250)'),
 ('GALLEY //', '56', None, '노부 100롤 BOX → 6BOX=600롤 / 3사표 720PKT: 롤·팩 중 무엇인지 확인'),
 ('GALLEY //', '57', None, '3사표에 요청 수량 0 — 필요 수량 확인'),
 ('GALLEY //', '60', None, '3사표에 요청 수량 0 — 필요 수량 확인'),
 ("GALLEY ADD'L", '30', None, '노부 재고 1개뿐 / 3사 견적 4개 → 3개 부족'),
 ("GALLEY ADD'L", '46', 6, '3사 견적은 6개 (옥슨은 5개 단위 판매)'),
 ('LSA', '26', None, '노부 문의: Survitec 부품 직접 수배 여부'),
 ('LSA', '27', None, '노부 문의: Survitec 부품 직접 수배 여부'),
 ('ENGINE // IOB-ONR-26-1208-3', '103', None, '노부 문의: 상세 사양 요청'),
 ('ENGINE // IOB-ONR-26-1208-3', '104', None, '노부 문의: 상세 사양 요청'),
 ('LIFEBOAT', '4', None, '노부 문의: V벨트 톱니 수 5 / 8 / 15 중 선택')]
L3 = []
for dkey, no, rec, why in QTY:
    x = one(dkey, no); y = x.get('m')
    L3.append((x, [f"{y['qty']:g} {y['unit']}" if y else None, rec, None, why]))

MONEY = '#,##0'
SHEETS = [
 ('① 3배이상', 'QUOTATION — ① 타사보다 3배 이상 비싼 품목', L1,
  [('노부\n원화', 2100, MONEY), ('옥슨\n단가', 2000, MONEY), ('한일후지\n단가', 2000, MONEY), ('ACE\n단가', 2000, MONEY), ('배수\n(최저比)', 1600, '0.0"배"'), ('차액\n(원×수량)', 2300, MONEY), ('구분 (타사 단가는 노부 단위 기준)', 8500, None)]),
 ('② 유사품목 가격차', 'QUOTATION — ② 이름이 같은데 가격차가 큰 품목', L2,
  [('노부\n원화', 2100, MONEY), ('옥슨\n단가', 2000, MONEY), ('한일후지\n단가', 2000, MONEY), ('ACE\n단가', 2000, MONEY), ('확인 내용', 10000, None)]),
 ('③ 수량조정', 'QUOTATION — ③ 수량 조정·확인 품목', L3,
  [('3사 견적\n수량', 2400, None), ('권장 수량\n(노부 단위)', 2400, '#,##0'), ('확정 수량', 2200, '#,##0'), ('사유', 11000, None)])]

if FACTOR:
    R = []
    for d in depts:
        for x in d['rows']:
            v = others(x).values()
            if x['price'] and v and 'n' not in x['nc'] and x['price']*RATE >= FACTOR*min(v):
                note = 'Please confirm pack size / unit.' if x['conv'] else None
                if x is one('DECK', '59'): note = 'Please also compare with item #60 (61-71-76) at SGD 6.95.'
                R.append((x, [None, None, note]))
    SHEETS = [('PRICE RE-CHECK', 'QUOTATION - PRICE RE-CHECK REQUEST', R,
               [('REVISED\nU/PRICE', 2400, '#,##0.00'), ('REVISED\nT/PRICE', 2400, '#,##0.00'), ('REMARKS', 7000, None)])]

ASK = {   # (부서, 번호): 본선에 보낼 질문
 ('DECK', '1'): 'Supplier asks to re-check required qty. Please confirm.',
 ('DECK', '5'): 'Quoted 2 COIL; other quotations are for 4 COIL. Please confirm required qty.',
 ('DECK', '6'): 'Quoted 2 COIL; other quotations are for 4 COIL. Please confirm required qty.',
 ('DECK', '8'): 'Quoted 2 COIL; other quotations are for 4 COIL. Please confirm required qty.',
 ('DECK', '22'): 'Quoted 50 PCS; other quotations are for 150 PCS. Please confirm.',
 ('DECK', '23'): 'Quoted 10 PCS; other quotations are for 20 PCS. Please confirm.',
 ('DECK', '24'): 'Quoted 10 PCS; other quotations are for 20 PCS. Please confirm.',
 ('DECK', '35'): 'Supplier asks to re-check qty (1 BOX = 100 PCS; other quotations: 500 PCS = 5 BOX).',
 ('DECK', '42'): 'Quoted 1 PC; other quotations are for 5 PCS. Please confirm.',
 ('DECK', '45'): 'Quoted 2 PCS; other quotations are for 10 PCS. Please confirm.',
 ('DECK', '50'): 'Quoted 10 PCS; other quotations are for 50 PCS. Please confirm.',
 ('DECK', '54'): 'Quoted 13 PKT of 40 (520 PCS); other quotations are for 1,500 PCS. Please confirm.',
 ('DECK', '55'): 'Quoted 200 PCS; other quotations are for 1,000 PCS. Please confirm.',
 ('DECK', '58'): 'Quoted 1 PC; other quotations are for 5 PCS. Please confirm.',
 ('LSA', '6'): 'Quoted 6 SET; other quotations are for 3 SET. Please confirm.',
 ('LSA', '26'): 'Supplier asks: direct arrangement with maker? Please confirm requirement.',
 ('LSA', '27'): 'Supplier asks: direct arrangement with maker? Please confirm requirement.',
 ('PPE', '13'): 'Quoted 10 PKT of 20 (200 PCS); other quotations are for 100 PCS. Please confirm.',
 ('ELECTRICAL', '9'): 'Please confirm if this duplicates Engine item #101 (Circlip kit).',
 ('ELECTRICAL', '10'): 'Please confirm if this duplicates Engine item #101 (Circlip kit).',
 ('ENGINE // IOB-ONR-26-1208-11', '3'): 'Supplier asks to re-check qty (1 BOX = 100 PCS). Please confirm.',
 ('ENGINE // IOB-ONR-26-1208-3', '100'): 'Minimum order 5 PCS; other quotations are for 1 PC. Is 5 PCS acceptable?',
 ('ENGINE // IOB-ONR-26-1208-3', '103'): 'Supplier needs more details. Please send maker / size / drawing or photo.',
 ('ENGINE // IOB-ONR-26-1208-3', '104'): 'Supplier needs more details. Please send maker / size / drawing or photo.',
 ('GALLEY //', '11'): 'Pack size differs (offer: 100 sheets x 60 PKT). Please confirm required number of sheets.',
 ('GALLEY //', '15'): 'Quoted 16 PCS; other quotations are for 15 PCS. Please confirm.',
 ('GALLEY //', '17'): 'Supplier asks to re-check qty (180 small boxes x 5 PKT per BOX). Please confirm.',
 ('GALLEY //', '28'): 'Supplier asks to re-check qty (pack of 100 offered). Please confirm.',
 ('GALLEY //', '30'): 'Quoted 250 BTL; other quotations are for 100 BTL. Please confirm.',
 ('GALLEY //', '56'): 'Supplier asks: 100 rolls or 100 PKT? (offer: 100 rolls per BOX). Please confirm.',
 ('GALLEY //', '57'): 'Required qty not clear. Please advise.',
 ('GALLEY //', '60'): 'Required qty not clear. Please advise.',
 ("GALLEY ADD'L", '30'): 'Supplier has only 1 PC in stock (others quoted 4 PCS). Please advise required qty.',
 ("GALLEY ADD'L", '46'): 'Quoted 10 PCS; other quotations are for 6 PCS. Please confirm.',
 ('LIFEBOAT', '4'): 'Supplier asks: PJ991 belt with 5, 8 or 15 teeth? Please advise.'}
if VESSEL:
    assert set(ASK) == {(k, n) for k, n, _, _ in QTY}
    SHEETS = [('VESSEL CHECK', 'QTY / COMMENT CONFIRMATION - TO VESSEL',
               [(one(k, n), [q, None, None]) for (k, n), q in ASK.items()],
               [('QUESTION TO VESSEL', 7500, None), ('CONFIRMED\nQTY', 2400, '#,##0'), ('VESSEL COMMENT', 6000, None)])]

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
profile = tempfile.mkdtemp(); pipe = 'nobu%d' % os.getpid()
proc = subprocess.Popen(['soffice', '--headless', '--norestore', f'-env:UserInstallation=file://{profile}', f'--accept=pipe,name={pipe};urp;'],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
try:
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
    for _ in range(60):
        try: ctx = resolver.resolve(f'uno:pipe,name={pipe};urp;StarOffice.ComponentContext'); break
        except Exception: time.sleep(0.5)
    desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(XLS), '_blank', 0, (pv('Hidden', True),))
    base = doc.Sheets.getByIndex(0).Name
    loc = uno.createUnoStruct('com.sun.star.lang.Locale')
    def fmt(s):
        f = doc.NumberFormats; k = f.queryKey(s, loc, False)
        return k if k != -1 else f.addNew(s, loc)
    line = BorderLine2(); line.Color = 0x808080; line.OuterLineWidth = 18; line.LineWidth = 18
    styles = doc.StyleFamilies.getByName('PageStyles')
    ps = doc.createInstance('com.sun.star.style.PageStyle'); styles.insertByName('NobuList', ps)
    ps.IsLandscape = True; ps.Width = 29700; ps.Height = 21000
    ps.LeftMargin = ps.RightMargin = ps.TopMargin = ps.BottomMargin = 800
    ps.ScaleToPagesX = 1; ps.ScaleToPagesY = 0
    for pos, (name, title, lst, cols) in enumerate(SHEETS, 1):
        doc.Sheets.copyByName(base, name, pos); ws = doc.Sheets.getByName(name)
        picked = {x['row']: vals for x, vals in lst}
        keep = list(range(1, 10)); blocks = []
        for i, d in enumerate(depts):
            rows = sorted(x['row'] for x in d['rows'] if x['row'] in picked)
            if not rows: continue
            keep.append(d['row']); keep += rows
            gap = depts[i+1]['row'] - 1 if i+1 < len(depts) else None
            if gap in blank: keep.append(gap)
            blocks.append((d['row'], rows))
        new = {r: n for n, r in enumerate(keep, 1)}
        used = ws.createCursor(); used.gotoEndOfUsedArea(False); last = max(used.RangeAddress.EndRow + 1, src.max_row)
        r = last
        while r >= 1:                      # 아래에서부터 남길 행 외 삭제
            if r in new: r -= 1; continue
            end = r
            while r >= 1 and r not in new: r -= 1
            ws.Rows.removeByIndex(r, end - r)
        ws.getCellRangeByName('I1:Z%d' % (len(keep) + 5)).clearContents(1023)
        ws.getCellRangeByName('D2').String = title
        ws.getCellRangeByName('G9').String = '합계'
        font = ws.getCellByPosition(3, new[blocks[0][1][0]] - 1)
        def style(c, head=False, wrap=False):
            c.CharFontName = font.CharFontName; c.CharFontNameAsian = font.CharFontNameAsian
            c.CharHeight = 9; c.CharHeightAsian = 9
            c.TopBorder = c.BottomBorder = c.LeftBorder = c.RightBorder = line
            c.VertJustify = 2; c.IsTextWrapped = wrap
            if head: c.CellBackColor = 0xD9E1F2; c.HoriJustify = 2; c.CharWeight = 150; c.CharWeightAsian = 150
        for j, (h, w, f) in enumerate(cols):
            col = 8 + j; ws.Columns.getByIndex(col).Width = w
            c = ws.getCellByPosition(col, 6); c.String = h; style(c, True, True)
        ws.Rows.getByIndex(6).Height = 900
        subs = []
        for drow, rows in blocks:
            ws.getCellByPosition(7, new[drow] - 1).Formula = '=SUM(H%d:H%d)' % (new[rows[0]], new[rows[-1]])
            subs.append('H%d' % new[drow])
            for r in rows:
                n = new[r] - 1
                for j, (val, (h, w, f)) in enumerate(zip(picked[r], cols)):
                    c = ws.getCellByPosition(8 + j, n)
                    if isinstance(val, str): c.String = val
                    elif val is not None: c.Value = val
                    style(c, wrap=f is None)
                    if f: c.NumberFormat = fmt(f); c.HoriJustify = 3
                    if h == '확정 수량' and not VESSEL: c.CellBackColor = 0xFFFF99
                ws.Rows.getByIndex(n).OptimalHeight = True
        ws.getCellRangeByName('H9').Formula = '=' + '+'.join(subs)
        if VESSEL:                        # 단가·금액 전부 삭제 후 열 숨김
            ws.getCellRangeByName('F3').Formula = '=DATE(2026;12;24)'
            ws.getCellRangeByName('E9:H9').clearContents(31 | 32)
            ws.Columns.getByIndex(5).Width = 3200     # 금액 열을 숨기면 날짜 칸이 좁아져 넓힘
            ws.getCellRangeByName('G7:H%d' % len(keep)).clearContents(31)
            for col in (6, 7): ws.Columns.getByIndex(col).IsVisible = False
            for drow, rows in blocks:
                for r in rows:
                    n = new[r] - 1
                    cell = ws.getCellByPosition(3, n); text = cell.String
                    m = re.search(r'<FYI[^>]*SGD[^>]*>', text)
                    if m:
                        cur = cell.createTextCursor(); cur.gotoStart(False)
                        cur.goRight(m.start(), False); cur.goRight(len(m.group()), True); cur.String = ''
                    for col in (9, 10): ws.getCellByPosition(col, n).CellBackColor = 0xFFFF99
        if FACTOR:
            ws.getCellRangeByName('G9').String = 'TOTAL'
            ws.getCellRangeByName('F3').Formula = '=DATE(2026;12;24)'
            for drow, rows in blocks:
                for r in rows:
                    n = new[r]
                    ws.getCellByPosition(9, n-1).Formula = '=IF(I%d="";"";E%d*I%d)' % (n, n, n)
                    ws.getCellByPosition(8, n-1).CellBackColor = 0xFFFF99
        ws.PageStyle = 'NobuList'
        area = CellRangeAddress(); area.Sheet = pos; area.StartColumn = 0; area.StartRow = 0
        area.EndColumn = 7 + len(cols); area.EndRow = len(keep) - 1
        ws.setPrintAreas((area,))
        head = CellRangeAddress(); head.Sheet = pos; head.StartRow = 6; head.EndRow = 6
        ws.setTitleRows(head); ws.setPrintTitleRows(True)
        print(name, len(lst), 'items')
    if SEND:
        doc.Sheets.removeByName(base)
        ws = doc.Sheets.getByIndex(0); area.Sheet = 0; ws.setPrintAreas((area,))
    doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv('FilterName', 'Calc MS Excel 2007 XML'),))
    doc.close(True)
    try: desktop.terminate()
    except Exception: pass
finally:
    try: proc.wait(timeout=30)
    except subprocess.TimeoutExpired: proc.kill()
