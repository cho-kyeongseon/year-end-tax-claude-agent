"""거래처 연말정산 요청자료 체크리스트(엑셀)를 만든다.

실행(작업 폴더에서):  python scripts/make_request_list.py [출력경로]
기본 출력: 거래처_요청자료_목록.xlsx (작업 폴더 바로 아래)
목록을 고치려면 아래 COMPANY_ITEMS / EMPLOYEE_ITEMS / EMP_COLS를 고치고 다시 실행한다.
기존 파일은 절대 덮어쓰지 않는다. 같은 이름이 있으면 <이름>_2.xlsx, _3.xlsx … 로 새로 만든다.
"""
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, '거래처_요청자료_목록.xlsx')

FONT = '맑은 고딕'
DONE, TODO, NA = '☑ 받음', '☐ 요청', '－ 해당없음'

# (받는 곳, 분류, 자료, 설명·용도, 대상, 중요★)
# ★ = 마루리빙(2026귀속)에서 빠져서 보류·확인 요청이 생긴 항목. 처음 요청할 때 꼭 함께 받는다.
COMPANY_ITEMS = [
    ('회사', '회사 정보', '법인명, 대표자, 사업자등록번호, 소재지', '원천징수영수증 원천징수의무자 칸', '회사', '★'),
    ('회사', '회사 정보', '담당자 연락처, 지급(영수)일, 2월 급여일', '정산 반영일 확인', '회사', ''),
    ('회사', '급여', '1~12월 급여대장(직원별·월별)', '과세급여, 비과세, 원천징수한 소득세·지방소득세', '전 직원', ''),
    ('회사', '급여', '비과세 항목 내역', '식대, 자가운전보조금, 보육수당, 생산직 연장·야간수당 등', '전 직원', ''),
    ('회사', '급여', '4대보험 직원 부담분(연간 합계·정산분)', '국민연금, 건강(장기요양 포함), 고용보험', '전 직원', ''),
    ('회사', '급여', '상여·연차수당 등 연말 확정 금액', '자료마다 금액이 다를 수 있음(퇴사자 연차수당 등)', '해당자', '★'),
    ('회사', '급여', '원천세 신고 내역', '간이세액 기납부 확인', '회사', ''),
    ('회사', '직원 정보', '직원 명단: 성명, 주민번호, 주소, 입사일, 퇴사일', '중도입사·퇴사자는 인사기록 근거로', '전 직원', '★'),
    ('회사', '직원 정보', '중도퇴사자 퇴사월 정산 여부와 실제 지급 여부', '모르면 중복 환급 위험', '퇴사자', '★'),
    ('회사', '직원 정보', '퇴사자 연락처', '안내 메일을 회사를 통해 전달할 때', '퇴사자', ''),
    ('회사', '감면·비과세', '중소기업 확인서(중소벤처기업부)와 업종', '중소기업 취업자 소득세 감면 판단', '감면 대상자 있을 때', '★'),
    ('회사', '감면·비과세', '감면대상명세서 세무서 제출 여부', '중소기업 취업자 감면', '감면 대상자 있을 때', '★'),
    ('회사', '감면·비과세', '생산직 연장근로: 직종, 직전 연도 총급여, 연장근로 기록', '연장근로수당 비과세 요건', '해당자', '★'),
    ('회사', '감면·비과세', '자가운전보조금: 본인 명의 차량(등록증 사본), 업무 사용', '자가운전보조금 비과세 요건', '해당자', '★'),
    ('회사', '감면·비과세', '보육수당: 대상 자녀 나이와 자녀 수', '보육수당 비과세 요건', '해당자', ''),
    ('회사', '참고', '작년 연말정산 결과(지급명세서·원천징수영수증)', '인적사항·부양가족 비교용(계산 근거로는 쓰지 않음)', '회사', ''),
    ('회사', '참고', '대표님 전달 사항(직원별 특이사항, 문의)', '', '회사', ''),
]
EMPLOYEE_ITEMS = [
    ('직원', '공통', '소득·세액공제신고서(서명본)', '안 내면 본인공제·표준세액공제만 적용', '전 직원', '★'),
    ('직원', '공통', '홈택스 간소화자료 PDF(본인·부양가족 전원)', '현금영수증·카드 페이지까지 빠짐없이. 가족은 자료 제공 동의 필요', '전 직원', '★'),
    ('직원', '부양가족', '부양가족 명단(관계, 생년월일, 동거, 장애인 여부)', '인적공제', '부양가족 있는 직원', ''),
    ('직원', '부양가족', '배우자·부양가족의 연간 소득 종류와 금액', '근로/일용근로/사업/기타. "알바"만으로는 판단 불가', '부양가족 있는 직원', '★'),
    ('직원', '부양가족', '다른 가족(배우자 등)이 같은 부양가족을 공제하는지', '중복공제 방지', '부양가족 있는 직원', '★'),
    ('직원', '부양가족', '가족관계증명서', '등본으로 확인 안 되는 가족이 있을 때', '해당자', ''),
    ('직원', '부양가족', '장애인증명서, 한부모·부녀자 요건 자료', '', '해당자', ''),
    ('직원', '중도입사', '전 직장 근로소득원천징수영수증(같은 해 전부)', '못 받으면 본인이 5월 합산신고', '중도입사자', '★'),
    ('직원', '중도입사', '전 직장 근무기간·4대보험 내역', '영수증에 없을 때', '중도입사자', ''),
    ('직원', '감면', '중소기업 취업자 소득세 감면신청서(법정서식)', '직원이 작성해 회사에 제출', '감면 대상자', '★'),
    ('직원', '감면', '나이, 병역 기간, 이전 감면 이력', '청년 나이 계산', '감면 대상자', ''),
    ('직원', '추가 증빙', '의료비: 간소화에 없는 영수증, 안경·렌즈, 실손 수령액', '', '해당자', ''),
    ('직원', '추가 증빙', '교육비: 교복·체험학습비, 취학 전 학원비 등', '', '해당자', ''),
    ('직원', '추가 증빙', '기부금 영수증(간소화에 없는 단체)', '', '해당자', ''),
    ('직원', '추가 증빙', '주택자금: 차입금 상환·이자상환증명서, 임대차계약서', '', '해당자', ''),
    ('직원', '추가 증빙', '월세: 임대차계약서, 이체 내역, 주민등록등본', '', '해당자', ''),
    ('직원', '추가 증빙', '연금저축·IRP 납입증명서', '간소화에 없을 때', '해당자', ''),
]
# 직원별 현황 시트의 열(직원마다 받을 자료 요약)
EMP_COLS = ['공제신고서', '간소화 PDF', '부양가족 소득', '중복공제 확인', '전 직장 영수증', '감면신청서', '추가 증빙']
EMP_ROWS = 20

# ---------- 스타일 ----------
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F = lambda **k: Font(name=FONT, size=k.pop('size', 10), **k)
fill = lambda c: PatternFill('solid', start_color=c, end_color=c)
HEAD_FILL, INPUT_FILL, GROUP_FILL = fill('1F4E78'), fill('FFF2CC'), fill('DDEBF7')
DONE_FILL, NA_FILL = fill('E2EFDA'), fill('F2F2F2')
WRAP = Alignment(wrap_text=True, vertical='center')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

wb = Workbook()

# ================= 시트 1: 요청자료 =================
ws = wb.active
ws.title = '요청자료'
ws.sheet_view.showGridLines = False

ws['A1'] = '연말정산 거래처 요청자료 체크리스트'
ws['A1'].font = F(size=16, bold=True, color='1F4E78')
ws.merge_cells('A1:J1')

info = [('업체명', '예) 마루리빙'), ('귀속연도', '예) 2026'), ('요청일', ''), ('회신 기한', '')]
for i, (k, v) in enumerate(info):
    r = 3 + i
    ws.cell(r, 2, k).font = F(bold=True)
    c = ws.cell(r, 3, v)
    c.font = F(color='808080', italic=bool(v))
    c.fill = INPUT_FILL
    c.border = BORDER
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
ws['C5'].number_format = ws['C6'].number_format = 'yyyy-mm-dd'

# 진행 현황(수식)
first = 12
last = first + len(COMPANY_ITEMS) + len(EMPLOYEE_ITEMS) + 2 - 1  # 그룹 머리 2줄 포함
rng = f'B{first}:B{last}'
summary = [
    ('전체 항목', f'=COUNTIF({rng},"{DONE}")+COUNTIF({rng},"{TODO}")+COUNTIF({rng},"{NA}")', '0'),
    ('받음', f'=COUNTIF({rng},"{DONE}")', '0'),
    ('남은 것', f'=COUNTIF({rng},"{TODO}")', '0'),
    ('진행률', f'=IFERROR(COUNTIF({rng},"{DONE}")/(COUNTIF({rng},"{DONE}")+COUNTIF({rng},"{TODO}")),0)', '0%'),
]
ws['F3'] = '진행 현황'
ws['F3'].font = F(bold=True)
for i, (k, fml, nf) in enumerate(summary):
    r = 4 + i
    ws.cell(r, 6, k).font = F()
    c = ws.cell(r, 7, fml)
    c.font = F(bold=True, size=11)
    c.number_format = nf
    c.alignment = CENTER
    c.border = BORDER
ws['F8'] = '★ 남은 것'
ws['F8'].font = F(color='C00000')
c = ws['G8']
c.value = f'=COUNTIFS({rng},"{TODO}",H{first}:H{last},"★")'
c.font = F(bold=True, size=11, color='C00000')
c.alignment = CENTER
c.border = BORDER

ws['I3'] = '쓰는 법'
ws['I3'].font = F(bold=True)
legend = [
    '노란 칸만 입력한다.',
    f'B열 확인: {DONE} / {TODO} / {NA} 중 고른다.',
    '받으면 받은 날짜를 적는다. 줄 색이 바뀐다.',
    '★ = 지난번(마루리빙 2026)에 빠져서 보류가 생긴 자료. 처음에 꼭 받는다.',
    '해당없음은 진행률 계산에서 빠진다.',
]
for i, t in enumerate(legend):
    ws.cell(4 + i, 9, '· ' + t).font = F(size=9, color='595959')

headers = ['번호', '확인', '받는 곳', '분류', '자료', '설명·용도', '대상', '중요', '받은 날짜', '메모']
widths = [6, 13, 8, 12, 46, 44, 16, 6, 12, 28]
hr = first - 1
for j, (h, w) in enumerate(zip(headers, widths), start=1):
    c = ws.cell(hr, j, h)
    c.font = F(bold=True, color='FFFFFF')
    c.fill = HEAD_FILL
    c.alignment = CENTER
    c.border = BORDER
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[hr].height = 22

dv = DataValidation(type='list', formula1=f'"{DONE},{TODO},{NA}"', allow_blank=True)
dv.error, dv.errorTitle = '목록에서 고르세요.', '확인'
ws.add_data_validation(dv)

r = first
n = 0
for title, items in (('1. 회사(거래처)가 줄 자료', COMPANY_ITEMS), ('2. 직원별로 받을 자료 (회사를 통해 받음)', EMPLOYEE_ITEMS)):
    ws.cell(r, 1, title).font = F(bold=True, color='1F4E78', size=11)
    for j in range(1, 11):
        ws.cell(r, j).fill = GROUP_FILL
        ws.cell(r, j).border = BORDER
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    ws.row_dimensions[r].height = 20
    r += 1
    for who, cat, item, desc, target, star in items:
        n += 1
        vals = [n, TODO, who, cat, item, desc, target, star, None, None]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(r, j, v)
            c.font = F(color='C00000', bold=True) if j == 8 else F()
            c.alignment = CENTER if j in (1, 2, 3, 8, 9) else WRAP
            c.border = BORDER
            if j in (2, 9, 10):
                c.fill = INPUT_FILL
        ws.cell(r, 9).number_format = 'yyyy-mm-dd'
        dv.add(ws.cell(r, 2))
        ws.row_dimensions[r].height = 30
        r += 1
assert r - 1 == last, (r - 1, last)

data = f'A{first}:J{last}'
ws.conditional_formatting.add(data, FormulaRule(formula=[f'$B{first}="{DONE}"'], fill=DONE_FILL, font=Font(name=FONT, color='808080')))
ws.conditional_formatting.add(data, FormulaRule(formula=[f'$B{first}="{NA}"'], fill=NA_FILL, font=Font(name=FONT, color='A6A6A6')))

ws.freeze_panes = f'C{first}'
ws.auto_filter.ref = f'A{hr}:J{last}'
ws.page_setup.orientation = 'landscape'
ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = f'{hr}:{hr}'

# ================= 시트 2: 직원별 현황 =================
es = wb.create_sheet('직원별 현황')
es.sheet_view.showGridLines = False
es['A1'] = '직원별 자료 수집 현황'
es['A1'].font = F(size=16, bold=True, color='1F4E78')
es['A2'] = f'칸마다 ○ 받음 / × 미수령 / － 해당없음 중 고른다. 성명·구분·메모는 직접 적는다. 4행은 예시이므로 지우고 써도 된다.'
es['A2'].font = F(size=9, color='595959')

eh = ['성명', '구분'] + EMP_COLS + ['완료율', '메모']
ew = [12, 12] + [12] * len(EMP_COLS) + [9, 30]
for j, (h, w) in enumerate(zip(eh, ew), start=1):
    c = es.cell(3, j, h)
    c.font = F(bold=True, color='FFFFFF')
    c.fill = HEAD_FILL
    c.alignment = CENTER
    c.border = BORDER
    es.column_dimensions[get_column_letter(j)].width = w
es.row_dimensions[3].height = 30

O, X, D = '○ 받음', '× 미수령', '－ 해당없음'
edv = DataValidation(type='list', formula1=f'"{O},{X},{D}"', allow_blank=True)
gdv = DataValidation(type='list', formula1='"계속근로,중도입사,중도퇴사"', allow_blank=True)
es.add_data_validation(edv)
es.add_data_validation(gdv)

c0, c1 = get_column_letter(3), get_column_letter(2 + len(EMP_COLS))
pc = 3 + len(EMP_COLS)
example = ['예) 홍길동', '중도입사', O, O, D, D, X, D, O]
for i in range(EMP_ROWS):
    r = 4 + i
    for j in range(1, len(eh) + 1):
        c = es.cell(r, j)
        c.border = BORDER
        c.font = F()
        c.alignment = CENTER if j != len(eh) else WRAP
        if j != pc:
            c.fill = INPUT_FILL
    if i == 0:
        for j, v in enumerate(example, start=1):
            es.cell(r, j, v).font = F(italic=True, color='808080')
        es.cell(r, len(eh), '전 직장 영수증 요청함(회신 대기)').font = F(italic=True, color='808080')
    rr = f'{c0}{r}:{c1}{r}'
    pcell = es.cell(r, pc, f'=IF(COUNTIF({rr},"{O}")+COUNTIF({rr},"{X}")=0,"",COUNTIF({rr},"{O}")/(COUNTIF({rr},"{O}")+COUNTIF({rr},"{X}")))')
    pcell.number_format = '0%'
    pcell.font = F(bold=True)
    edv.add(rr)
    gdv.add(es.cell(r, 2))
    es.row_dimensions[r].height = 20

er = f'{c0}4:{c1}{3 + EMP_ROWS}'
es.conditional_formatting.add(er, FormulaRule(formula=[f'{c0}4="{O}"'], fill=DONE_FILL))
es.conditional_formatting.add(er, FormulaRule(formula=[f'{c0}4="{X}"'], fill=fill('FCE4D6'), font=Font(name=FONT, color='C00000', bold=True)))
es.conditional_formatting.add(er, FormulaRule(formula=[f'{c0}4="{D}"'], fill=NA_FILL, font=Font(name=FONT, color='A6A6A6')))
es.freeze_panes = 'C4'
es.page_setup.orientation = 'landscape'
es.page_setup.fitToWidth, es.page_setup.fitToHeight = 1, 0
es.sheet_properties.pageSetUpPr.fitToPage = True

def free_path(p):
    """같은 이름 파일이 있으면 덮어쓰지 않고 _2, _3 … 을 붙인 새 이름을 쓴다."""
    if not os.path.exists(p):
        return p
    stem, ext = os.path.splitext(p)
    n = 2
    while os.path.exists(f'{stem}_{n}{ext}'):
        n += 1
    return f'{stem}_{n}{ext}'


out = free_path(OUT)
wb.save(out)
print(out)
