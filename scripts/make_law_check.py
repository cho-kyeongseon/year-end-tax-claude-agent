"""기준 파일 ↔ 법령 대조 체크리스트 엑셀을 만든다(연도와 상관없이 쓴다).

실행(작업 폴더에서):
  python scripts/make_law_check.py --data .claude/yeonmal/법령대조_<연도>귀속.json --out 법령대조_<연도>귀속.xlsx \
      [--impact 업체/<업체명>/<연도>귀속/<날짜>/팀작업결과물/_work/법령대조_영향.json]

--impact를 주면 영향 칸에 직원 이름과 금액을 넣고 "직원별 영향" 시트를 만든다.
영향 JSON에는 직원 이름이 들어가므로 업체 폴더(USB, .gitignore)에만 둔다. 결과 xlsx도 GitHub에 올라가지 않는다.
영향 JSON: 업체, 귀속연도, 근거, 합계{지금 소득세 차감, 지금 지방 차감}, 영향 요약{번호: 문장},
           행[{번호, 성명, 구분(결정세액/소득세 차감징수/지방 결정세액/지방 차감징수), 지금, 바뀌면, 비고}]

JSON: 제목, 대상, 대조일, 방법, 주의[문장],
      항목[{번호, 판정(법령과 다름/판단 필요/문구 보완/일치), 항목, 위치, 기준, 조문, 법령, 이유, 영향, 확인 못 한 것}]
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
ap.add_argument('--impact', help='업체별 영향 JSON(직원 이름·금액, USB에만 둔다). 주면 영향 칸에 이름을 넣고 "직원별 영향" 시트를 만든다')
a = ap.parse_args()
d = json.load(open(a.data, encoding='utf-8'))
imp = json.load(open(a.impact, encoding='utf-8')) if a.impact else None
if imp:
    for it in d['항목']:
        if it['번호'] in imp.get('영향 요약', {}):
            it['영향'] = f"[{imp['업체']}] " + imp['영향 요약'][it['번호']]

FONT = '맑은 고딕'
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F = lambda **k: Font(name=FONT, size=k.pop('size', 10), **k)
fill = lambda c: PatternFill('solid', start_color=c, end_color=c)
HEAD, INPUT = fill('1F4E78'), fill('FFF2CC')
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

JUDGE = {  # 판정별 글자색·배경
    '법령과 다름': ('C00000', 'FCE4D6'),
    '판단 필요': ('9C5700', 'FFEB9C'),
    '문구 보완': ('1F4E78', 'DDEBF7'),
    '일치': ('375623', 'E2EFDA'),
}
DECIDE = ['미정', '기준 유지', '법령대로 수정', '해당없음']
DONE = ['☐', '☑']

wb = Workbook()
ws = wb.active
ws.title = '법령대조'
ws.sheet_view.showGridLines = False

ws['A1'] = d['제목']
ws['A1'].font = F(size=16, bold=True, color='1F4E78')
for i, (k, v) in enumerate([('대상', d['대상']), ('대조일', d['대조일']), ('방법', d['방법'])]):
    ws.cell(3 + i, 1, k).font = F(bold=True)
    ws.cell(3 + i, 2, v).font = F()
    ws.merge_cells(start_row=3 + i, start_column=2, end_row=3 + i, end_column=6)

headers = ['번호', '판정', '항목', '기준 파일 위치', '지금 기준(강사 정답)', '조문', '법령 내용', '왜 다른가',
           '영향', '확인 못 한 것', '강사 확인', '결정', '처리', '메모']
widths = [6, 11, 24, 18, 30, 16, 36, 36, 36, 20, 13, 13, 6, 22]
first = 14
hr = first - 1
items = d['항목']
last = first + len(items) - 1
J = f'B{first}:B{last}'
L = f'L{first}:L{last}'
M = f'M{first}:M{last}'

ws['H3'] = '요약'
ws['H3'].font = F(bold=True)
summ = [(k, f'=COUNTIF({J},"{k}")') for k in JUDGE] + [
    ('결정 남은 것(일치 제외)', f'=COUNTIFS({J},"<>일치",{L},"미정")'),
    ('처리 남은 것(일치 제외)', f'=COUNTIFS({J},"<>일치",{M},"☐")'),
]
for i, (k, fml) in enumerate(summ):
    r = 4 + i
    c = ws.cell(r, 8, k)
    c.font = F(color=JUDGE[k][0], bold=True) if k in JUDGE else F(bold=True)
    v = ws.cell(r, 9, fml)
    v.font, v.alignment, v.border = F(bold=True, size=11), CENTER, BORDER
    if k in JUDGE:
        v.fill = fill(JUDGE[k][1])

ws['K3'] = '쓰는 법·주의'
ws['K3'].font = F(bold=True)
notes = ['노란 칸(강사 확인·결정·처리·메모)만 입력한다.', '판정 색: 빨강=법령과 다름, 노랑=판단 필요, 파랑=문구 보완, 초록=일치'] + d.get('주의', [])
for i, t in enumerate(notes):
    c = ws.cell(4 + i, 11, '· ' + t)
    c.font = F(size=9, color='595959')

for j, (h, w) in enumerate(zip(headers, widths), start=1):
    c = ws.cell(hr, j, h)
    c.font, c.fill, c.alignment, c.border = F(bold=True, color='FFFFFF'), HEAD, CENTER, BORDER
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[hr].height = 30

kdv = DataValidation(type='list', formula1='"☐ 질문 전,↗ 질문함,☑ 답변 받음,－ 필요없음"', allow_blank=True)
ddv = DataValidation(type='list', formula1='"' + ','.join(DECIDE) + '"', allow_blank=True)
pdv = DataValidation(type='list', formula1='"' + ','.join(DONE) + '"', allow_blank=True)
for dv in (kdv, ddv, pdv):
    ws.add_data_validation(dv)

for i, it in enumerate(items):
    r = first + i
    ok = it['판정'] == '일치'
    need_teacher = it['판정'] == '법령과 다름'
    vals = [it['번호'], it['판정'], it['항목'], it['위치'], it['기준'], it['조문'], it['법령'], it['이유'],
            it['영향'], it['확인 못 한 것'],
            '☐ 질문 전' if need_teacher else '－ 필요없음',
            '해당없음' if ok else '미정',
            '☑' if ok else '☐', None]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(r, j, v)
        c.border = BORDER
        c.font = F(bold=(j in (1, 3)))
        c.alignment = CENTER if j in (1, 2, 11, 12, 13) else WRAP
        if j >= 11:
            c.fill = INPUT
    fg, bg = JUDGE.get(it['판정'], ('000000', 'FFFFFF'))
    ws.cell(r, 2).font = F(bold=True, color=fg)
    ws.cell(r, 2).fill = fill(bg)
    kdv.add(ws.cell(r, 11))
    ddv.add(ws.cell(r, 12))
    pdv.add(ws.cell(r, 13))
    longest = max(len(str(it.get(k, ''))) / max(widths[headers.index(h)] / 1.9, 1)
                  for k, h in (('기준', '지금 기준(강사 정답)'), ('법령', '법령 내용'), ('이유', '왜 다른가'), ('영향', '영향'), ('항목', '항목')))
    ws.row_dimensions[r].height = max(32, 15 * (int(longest) + 1) + 4)

ws.conditional_formatting.add(f'A{first}:N{last}', FormulaRule(formula=[f'AND($B{first}<>"일치",$M{first}="☑")'],
                              fill=fill('F2F2F2'), font=Font(name=FONT, color='808080')))
ws.freeze_panes = f'D{first}'
ws.auto_filter.ref = f'A{hr}:N{last}'
ws.page_setup.orientation = 'landscape'
ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = f'{hr}:{hr}'

# ---------- 직원별 영향 시트 ----------
if imp:
    es = wb.create_sheet('직원별 영향')
    es.sheet_view.showGridLines = False
    es['A1'] = f"{imp['업체']} {imp['귀속연도']}년 귀속 — 법령대로 바꾸면 직원별로 얼마가 달라지나"
    es['A1'].font = F(size=16, bold=True, color='1F4E78')
    es['A2'] = f"근거: {imp.get('근거', '')}  (금액 단위 원. −는 환급, +는 추가납부. 실제로 바꾼 것이 아니라 '바꾸면'의 값이다)"
    es['A2'].font = F(size=9, color='595959')

    eh = ['번호', '판정', '성명', '구분', '지금(기준 v2)', '법령대로 바꾸면', '차이', '비고']
    ew = [7, 11, 10, 16, 15, 15, 13, 46]
    rows = imp['행']
    ef = 12
    el = ef + len(rows) - 1
    judge_of = {it['번호']: it['판정'] for it in d['항목']}

    # 요약(수식)
    tot = imp.get('합계', {})
    es['A4'] = '합계가 어떻게 바뀌나'
    es['A4'].font = F(bold=True)
    summ = [
        ('지금 7명 합계 — 소득세 차감', tot.get('지금 소득세 차감'), None),
        ('A-1 적용 시 — 소득세 차감', f'=E5+SUMIFS(G{ef}:G{el},A{ef}:A{el},"A-1",D{ef}:D{el},"소득세 차감징수")', None),
        ('지금 7명 합계 — 지방 차감', tot.get('지금 지방 차감'), None),
        ('A-1 적용 시 — 지방 차감', f'=E7+SUMIFS(G{ef}:G{el},A{ef}:A{el},"A-1",D{ef}:D{el},"지방 차감징수")', None),
        ('B-1 적용 시 — 지방 차감', f'=E7+SUMIFS(G{ef}:G{el},A{ef}:A{el},"B-1",D{ef}:D{el},"지방 차감징수")', None),
    ]
    for i, (k, v, _) in enumerate(summ):
        r = 5 + i
        es.cell(r, 1, k).font = F()
        es.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = es.cell(r, 5, v)
        c.number_format = '+#,##0;-#,##0;0'
        c.font, c.alignment, c.border = F(bold=True), CENTER, BORDER
    es.cell(10, 1, '※ A-1과 B-1을 함께 바꾸면 두 항목에 모두 걸린 직원의 지방소득세는 따로 다시 계산해야 한다(두 차이를 단순히 더하지 않는다).').font = F(size=9, color='C00000')

    for j, (h, w) in enumerate(zip(eh, ew), start=1):
        c = es.cell(ef - 1, j, h)
        c.font, c.fill, c.alignment, c.border = F(bold=True, color='FFFFFF'), HEAD, CENTER, BORDER
        es.column_dimensions[get_column_letter(j)].width = w
    es.row_dimensions[ef - 1].height = 24
    for i, rw in enumerate(rows):
        r = ef + i
        jd = judge_of.get(rw['번호'], '')
        vals = [rw['번호'], jd, rw['성명'], rw['구분'], rw['지금'], rw['바뀌면'], f'=F{r}-E{r}', rw.get('비고', '')]
        for j, v in enumerate(vals, start=1):
            c = es.cell(r, j, v)
            c.border = BORDER
            c.font = F(bold=(j == 3))
            c.alignment = CENTER if j <= 4 else (WRAP if j == 8 else Alignment(horizontal='right', vertical='center'))
            if j in (5, 6, 7):
                c.number_format = '+#,##0;-#,##0;0'
        if jd in JUDGE:
            es.cell(r, 2).font = F(bold=True, color=JUDGE[jd][0])
            es.cell(r, 2).fill = fill(JUDGE[jd][1])
        es.row_dimensions[r].height = 30
    es.conditional_formatting.add(f'G{ef}:G{el}', FormulaRule(formula=[f'G{ef}>0'], font=Font(name=FONT, color='C00000', bold=True)))
    es.conditional_formatting.add(f'G{ef}:G{el}', FormulaRule(formula=[f'G{ef}<0'], font=Font(name=FONT, color='1F4E78', bold=True)))
    es.freeze_panes = f'A{ef}'
    es.auto_filter.ref = f'A{ef - 1}:H{el}'
    es.page_setup.orientation = 'landscape'
    es.page_setup.fitToWidth, es.page_setup.fitToHeight = 1, 0
    es.sheet_properties.pageSetUpPr.fitToPage = True


def free_path(p):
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
