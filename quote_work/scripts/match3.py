# 옥슨·한일후지·ACE-RMS 3사 비교표(12/14) 품목을 노부마린 품목에 IMPA/품명으로 대응
import re, openpyxl
from difflib import SequenceMatcher
def num(v):
    try: return float(str(v).replace(',', ''))
    except: return None
def load3(path):
    wb = openpyxl.load_workbook(path, data_only=True); out = []
    for ws in wb:
        if ws.title in ('요약', '확인필요'): continue
        hdr = False
        for row in ws.iter_rows(values_only=True):
            row = list(row) + [None]*20
            if row[0] == 'No' and row[2] == '품명':
                hdr = True; continue
            if not hdr or row[2] in (None, ''): continue
            if num(row[0]) is None: continue
            out.append(dict(sheet=ws.title, no=int(num(row[0])), code=re.sub(r'\D', '', str(row[1] or '')), name=str(row[2]), qty=num(row[3]), unit=str(row[4] or ''),
                up=dict(o=num(row[5]), h=num(row[6]), r=num(row[7])), amt=dict(o=num(row[8]), h=num(row[9]), r=num(row[10])),
                cmp=str(row[12] or ''), memo=str(row[13] or ''), spec=dict(o=row[14], h=row[15], r=row[16]), used=False))
    return out
def norm(s): return re.sub(r'[^a-z0-9가-힣]+', ' ', str(s).lower()).strip()
def sim(a, b):
    a, b = norm(a), norm(b)
    ta, tb = set(a.split()), set(b.split())
    j = len(ta & tb) / max(1, min(len(ta), len(tb)))
    return 0.5*SequenceMatcher(None, a[:90], b[:90]).ratio() + 0.5*j
def code_of(c):
    d = re.sub(r'\D', '', c or ''); return d if len(d) == 6 else ''
# 노부 부서 → 3사 시트 (우선 검색 범위)
def pref(dept):
    d = dept
    if d.startswith('GALLEY'): return ('갤리장비', '갤리소모품', '식기세척기부품')
    if d.startswith('ENGINE – BATTERY'): return ('배터리',)
    if d.startswith('ENGINE // IOB-ONR-26-1208-11'): return ('시큐리티씰',)
    if d.startswith('ENGINE'): return ('기관',)
    if d.startswith('DECK – PPE'): return ('PPE', '갑판', 'LSA·FFE')
    if d.startswith('DECK'): return ('갑판',)
    if d.startswith('CARGO'): return ('카고',)
    if d.startswith('PRINTER'): return ('카트리지', '문구')
    if d.startswith('ELECTRICAL'): return ('전기', 'RS전기')
    if d.startswith('LSA'): return ('LSA·FFE',)
    if d.startswith('PPE'): return ('PPE',)
    if d.startswith('LIFEBOAT'): return ('구명정',)
    return ()
def match(depts, items):
    rows = [(d, x) for d in depts for x in d['rows']]
    cand = []
    for i, (d, x) in enumerate(rows):
        p = pref(d['name']); c = code_of(x['code']); nm = x['name'] + ' ' + x['note']
        for j, y in enumerate(items):
            inpref = y['sheet'] in p
            same_code = bool(c) and y['code'] == c
            if not (inpref or same_code): continue
            s = sim(nm, y['name'])
            q = 0.1 if x['qty'] == y['qty'] else 0
            no = 0.08 if inpref and str(y['no']) == x['no'] else 0
            score = s + q + no + (0.6 if same_code else 0) + (0.15 if inpref else 0)
            cb = bool(c) and bool(y['code']) and y['code'] != c
            if cb and s < 0.75: continue          # IMPA가 서로 다르면 품명이 거의 같을 때만
            if not same_code and s < 0.45: continue
            cand.append((score, s, i, j))
    cand.sort(reverse=True)
    done = {}; 
    for score, s, i, j in cand:
        if i in done or items[j]['used']: continue
        done[i] = (j, s); items[j]['used'] = True
    for i, (d, x) in enumerate(rows):
        if i in done: x['m'] = items[done[i][0]]; x['sim'] = done[i][1]
