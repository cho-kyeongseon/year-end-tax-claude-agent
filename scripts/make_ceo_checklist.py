"""거래처(대표님) 확인사항 체크리스트 엑셀을 만든다. 업체와 연도에 상관없이 쓴다.

실행(작업 폴더에서):
  python scripts/make_ceo_checklist.py --data <확인사항.json> --out <대표님_확인사항.xlsx>

JSON 형식(예: 업체/마루리빙/2026귀속/20261114/팀작업결과물/_work/대표님_확인사항.json)
  업체명, 귀속연도, 자료 날짜, 작성일, 회신 기한, 근거, 주의[문장], 일정[[항목, 내용]],
  항목[{구분, 대상, 주제, 물어볼 것, 답에 따라 바뀌는 것, 묻는 곳, 기한, 비고}]
  - 구분은 "1. ..." 처럼 번호로 시작한다. 같은 구분끼리 묶이고, 항목 번호는 "1-1", "1-2"로 붙는다.
  - 구분 1(꼭 먼저 확인)의 남은 건수를 따로 센다.
기존 파일은 절대 덮어쓰지 않는다. 같은 이름이 있으면 <이름>_2.xlsx, _3.xlsx … 로 새로 만든다.
"""
import argparse
import json
import os

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ap = argparse.ArgumentParser()
ap.add_argument('--data', required=True)
ap.add_argument('--out', required=True)
a = ap.parse_args()
d = json.load(open(a.data, encoding='utf-8'))

FONT = '맑은 고딕'
NEW, ASKED, OK, NA = '☐ 질문 전', '↗ 질문함', '☑ 확인됨', '－ 해당없음'
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F = lambda **k: Font(name=FONT, size=k.pop('size', 10), **k)
fill = lambda c: PatternFill('solid', start_color=c, end_color=c)
HEAD, INPUT, GROUP = fill('1F4E78'), fill('FFF2CC'), fill('DDEBF7')
WRAP = Alignment(wrap_text=True, vertical='center')
WRAP_TOP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

# 구분별로 묶기(입력 순서 유지)
groups = []
for it in d['항목']:
    if not groups or groups[-1][0] != it['구분']:
        groups.append((it['구분'], []))
    groups[-1][1].append(it)

wb = Workbook()
ws = wb.active
ws.title = '확인사항'
ws.sheet_view.showGridLines = False

ws['A1'] = f"{d['업체명']} 대표님 확인사항 — {d['귀속연도']}년 귀속 연말정산"
ws['A1'].font = F(size=16, bold=True, color='1F4E78')
ws.merge_cells('A1:L1')

info = [('업체명', d['업체명']), ('귀속연도', d['귀속연도']), ('자료 날짜', d['자료 날짜']),
        ('작성일', d['작성일']), ('회신 기한', d['회신 기한'])]
for i, (k, v) in enumerate(info):
    r = 3 + i
    ws.cell(r, 2, k).font = F(bold=True)
    c = ws.cell(r, 3, v)
    c.font = F()
    c.border = BORDER
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)

headers = ['번호', '확인', '대상', '주제', '물어볼 것', '답에 따라 바뀌는 것', '묻는 곳', '기한',
           '답변·결과', '확인일', '다시 계산', '비고']
widths = [6, 12, 13, 22, 50, 46, 10, 12, 34, 11, 10, 24]
first = 12
hr = first - 1
n_rows = len(d['항목']) + len(groups)
last = first + n_rows - 1
st = f'B{first}:B{last}'
no = f'A{first}:A{last}'

ws['F3'] = '진행 현황'
ws['F3'].font = F(bold=True)
summary = [
    ('전체', f'=COUNTA({st})', '0'),
    ('확인됨', f'=COUNTIF({st},"{OK}")', '0'),
    ('질문함(회신 대기)', f'=COUNTIF({st},"{ASKED}")', '0'),
    ('질문 전', f'=COUNTIF({st},"{NEW}")', '0'),
    ('진행률', f'=IFERROR(COUNTIF({st},"{OK}")/(COUNTIF({st},"{OK}")+COUNTIF({st},"{ASKED}")+COUNTIF({st},"{NEW}")),0)', '0%'),
]
for i, (k, fml, nf) in enumerate(summary):
    r = 4 + i
    ws.cell(r, 6, k).font = F()
    c = ws.cell(r, 7, fml)
    c.font, c.number_format, c.alignment, c.border = F(bold=True, size=11), nf, CENTER, BORDER
ws['F9'] = '1번(꼭 먼저) 남은 것'
ws['F9'].font = F(color='C00000', bold=True)
c = ws['G9']
c.value = f'=COUNTIF({no},"1-*")-COUNTIFS({no},"1-*",{st},"{OK}")-COUNTIFS({no},"1-*",{st},"{NA}")'
c.font, c.alignment, c.border = F(bold=True, size=11, color='C00000'), CENTER, BORDER

ws['I3'] = '쓰는 법·주의'
ws['I3'].font = F(bold=True)
notes = ['노란 칸만 입력한다. 확인 칸은 질문 전 → 질문함 → 확인됨 순서로 바꾼다.',
         '답을 받으면 답변·결과, 확인일, 다시 계산(필요/불필요)을 적는다.'] + d.get('주의', [])
for i, t in enumerate(notes):
    ws.cell(4 + i, 9, '· ' + t).font = F(size=9, color='595959')

for j, (h, w) in enumerate(zip(headers, widths), start=1):
    c = ws.cell(hr, j, h)
    c.font, c.fill, c.alignment, c.border = F(bold=True, color='FFFFFF'), HEAD, CENTER, BORDER
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[hr].height = 22

sdv = DataValidation(type='list', formula1=f'"{NEW},{ASKED},{OK},{NA}"', allow_blank=True)
rdv = DataValidation(type='list', formula1='"필요,불필요"', allow_blank=True)
ws.add_data_validation(sdv)
ws.add_data_validation(rdv)

r = first
for gi, (title, items) in enumerate(groups, start=1):
    ws.cell(r, 1, title).font = F(bold=True, color='1F4E78', size=11)
    for j in range(1, len(headers) + 1):
        ws.cell(r, j).fill = GROUP
        ws.cell(r, j).border = BORDER
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
    ws.row_dimensions[r].height = 20
    r += 1
    gno = title.split('.')[0].strip()
    for ii, it in enumerate(items, start=1):
        vals = [f'{gno}-{ii}', NEW, it['대상'], it['주제'], it['물어볼 것'], it['답에 따라 바뀌는 것'],
                it['묻는 곳'], it['기한'], None, None, None, it.get('비고', '')]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(r, j, v)
            c.border = BORDER
            c.font = F(bold=True) if j == 4 else F()
            c.alignment = CENTER if j in (1, 2, 7, 8, 10, 11) else WRAP_TOP if j in (5, 6, 9) else WRAP
            if j in (2, 9, 10, 11):
                c.fill = INPUT
        ws.cell(r, 10).number_format = 'yyyy-mm-dd'
        sdv.add(ws.cell(r, 2))
        rdv.add(ws.cell(r, 11))
        lines = max(len(str(it['물어볼 것'])) // 30 + str(it['물어볼 것']).count('\n') + 1,
                    len(str(it['답에 따라 바뀌는 것'])) // 28 + str(it['답에 따라 바뀌는 것']).count('\n') + 1, 2)
        ws.row_dimensions[r].height = 15 * lines + 4
        r += 1
assert r - 1 == last

data = f'A{first}:L{last}'
ws.conditional_formatting.add(data, FormulaRule(formula=[f'$B{first}="{OK}"'], fill=fill('E2EFDA'), font=Font(name=FONT, color='808080')))
ws.conditional_formatting.add(data, FormulaRule(formula=[f'$B{first}="{NA}"'], fill=fill('F2F2F2'), font=Font(name=FONT, color='A6A6A6')))
ws.conditional_formatting.add(f'B{first}:B{last}', FormulaRule(formula=[f'$B{first}="{ASKED}"'], fill=fill('DDEBF7'), font=Font(name=FONT, color='1F4E78', bold=True)))
ws.conditional_formatting.add(f'K{first}:K{last}', FormulaRule(formula=[f'$K{first}="필요"'], font=Font(name=FONT, color='C00000', bold=True)))

ws.freeze_panes = f'C{first}'
ws.auto_filter.ref = f'A{hr}:L{last}'
ws.page_setup.orientation = 'landscape'
ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = f'{hr}:{hr}'

# 일정 시트
es = wb.create_sheet('일정')
es.sheet_view.showGridLines = False
es['A1'] = '일정'
es['A1'].font = F(size=16, bold=True, color='1F4E78')
for j, (h, w) in enumerate(zip(['항목', '내용', '완료'], [20, 60, 10]), start=1):
    c = es.cell(3, j, h)
    c.font, c.fill, c.alignment, c.border = F(bold=True, color='FFFFFF'), HEAD, CENTER, BORDER
    es.column_dimensions[get_column_letter(j)].width = w
cdv = DataValidation(type='list', formula1='"☐,☑"', allow_blank=True)
es.add_data_validation(cdv)
for i, (k, v) in enumerate(d.get('일정', [])):
    r = 4 + i
    for j, val in enumerate([k, v, '☐'], start=1):
        c = es.cell(r, j, val)
        c.font, c.border = F(bold=(j == 1)), BORDER
        c.alignment = CENTER if j == 3 else WRAP
    es.cell(r, 3).fill = INPUT
    cdv.add(es.cell(r, 3))
    es.row_dimensions[r].height = 22
nr = 5 + len(d.get('일정', []))
es.cell(nr, 1, '근거: ' + d.get('근거', '')).font = F(size=9, color='595959')
es.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=3)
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


out = free_path(a.out)
wb.save(out)
print(out)
