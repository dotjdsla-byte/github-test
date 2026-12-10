# ONEIROI F.W. 살균기 은탄소 필터 — 이사님 보고용 1장 요약 (3사 견적)
import sys, openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
out=sys.argv[1]
wb=openpyxl.Workbook(); ws=wb.active; ws.title='F.W.살균기 필터'
F='맑은 고딕'; thin=Side(style='thin',color='999999'); bd=Border(top=thin,bottom=thin,left=thin,right=thin)
def c(ref,v,b=False,sz=10,al='left',fill=None,fmt=None,color=None):
    x=ws[ref]; x.value=v; x.font=Font(name=F,bold=b,size=sz,color=color); x.alignment=Alignment(horizontal=al,vertical='center',wrap_text=True)
    if fill: x.fill=PatternFill('solid',fgColor=fill)
    if fmt: x.number_format=fmt
    return x
c('A1','ONEIROI  F.W. 살균기 은탄소 필터 견적 비교',True,14); ws.merge_cells('A1:G1')
c('A2','삼건(SAMKUN CENTURY) F.W. STERILIZER JSA-5000 · SKPM-SML-077-01 · SILVER CARBON WOUND FILTER · 수량 2개 · 본선 요청 11/27 (Routine, 싱가포르 12월 입항) · 단위 KRW',sz=9); ws.merge_cells('A2:G2')
ws.row_dimensions[2].height=30
hd=['업체','단가','수량','합계','납기','구분','조건 · 비고']
for i,h in enumerate(hd): c(f'{"ABCDEFG"[i]}4',h,True,al='center',fill='E7E6E6').border=bd
rows=[('S1 마린',252000,2,'5 영업일','OEM (정품 공장 생산)','견적일 12/10 · 인증서 언급 없음'),
      ('RMS',253000,2,'5일','정품 (GENUINE)','견적일 11/30 · 인증서(CERT) 포함 · 선결제 · 견적 유효 10일(12/10 만료)'),
      ('옥슨',437000,2,'5일','정품 (GENUINE)','견적일 12/10 · 인증서 포함 · 납품 후 1개월 결제 · 유효 20일(12/30까지)')]
for n,(s,u,q,lt,org,note) in enumerate(rows):
    r=5+n
    c(f'A{r}',s,True,al='center'); c(f'B{r}',u,al='right',fmt='#,##0'); c(f'C{r}',q,al='center')
    c(f'D{r}',f'=B{r}*C{r}',al='right',fmt='#,##0'); c(f'E{r}',lt,al='center'); c(f'F{r}',org,al='center'); c(f'G{r}',note)
    for col in 'ABCDEFG': ws[f'{col}{r}'].border=bd
    ws.row_dimensions[r].height=32
ws.conditional_formatting.add('B5:B7',FormulaRule(formula=['B5=MIN($B$5:$B$7)'],fill=PatternFill('solid',bgColor='C6EFCE',fgColor='C6EFCE')))
ws.conditional_formatting.add('D5:D7',FormulaRule(formula=['D5=MIN($D$5:$D$7)'],fill=PatternFill('solid',bgColor='C6EFCE',fgColor='C6EFCE')))
c('A9','요약',True,11)
lines=['① 최저가는 S1 마린 504,000원 — RMS(506,000원)와 사실상 같고, 옥슨(874,000원)은 약 370,000원(73%) 높음.',
       '② 납기는 3곳 모두 5일로 차이 없음.',
       '③ RMS·옥슨은 정품 + 인증서 포함. S1은 OEM(정품 공장 생산)이며 인증서 포함 여부 미확인 → 필요 시 S1에 확인.',
       '④ RMS 견적은 유효기간 10일(11/30 기준 12/10 만료) → 발주 시 재확인 필요. 옥슨은 12/30까지.',
       '※ 3곳 모두 운송비·본선 인도비는 별도 (옥슨 EX WORKS 부산 / RMS EX-WORKS KOREA).']
for i,t in enumerate(lines):
    ws.merge_cells(f'A{10+i}:G{10+i}'); c(f'A{10+i}',t,sz=10); ws.row_dimensions[10+i].height=24
for col,w in zip('ABCDEFG',[12,12,7,13,10,20,52]): ws.column_dimensions[col].width=w
ws.sheet_view.showGridLines=False
ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.sheet_properties.pageSetUpPr=openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
wb.save(out)
