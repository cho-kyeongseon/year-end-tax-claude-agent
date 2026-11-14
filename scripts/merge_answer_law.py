"""강사 정답 엑셀을 베이스로, 법령 대조 결과를 합친 엑셀을 만든다(원본은 읽기만 한다).

실행(작업 폴더에서):
  python scripts/merge_answer_law.py --base <강사 정답.xlsx> --data <강사정답_법령대조.json> \
      [--impact <법령대조_영향.json>] --out <결과.xlsx>

- 강사 파일의 시트를 그대로 두고 맨 앞에 '법령대조' 시트, 끝에 '직원별 영향' 시트(--impact)를 더한다.
- 대조 대상 셀(항목의 '위치')에 메모를 단다. 법령대조 시트의 위치를 누르면 그 셀로 이동한다.
- 강사 파일의 값·수식은 바꾸지 않는다.
- 기존 파일은 절대 덮어쓰지 않는다. 같은 이름이 있으면 <이름>_2.xlsx, _3.xlsx … 로 새로 만든다.
- 강사 정답과 직원 이름이 들어가므로 결과는 USB에만 둔다(.gitignore: *.xlsx).

데이터 JSON: 제목, 기준 파일, 대조일, 방법, 주의[문장],
  항목[{번호, 판정, 위치("시트!셀"), 추가 위치, 강사 처리, 조문, 법령, 차이, 영향, 대조표, 메모}]
영향 JSON: scripts/make_law_check.py 설명과 같다.
"""
import argparse
import json
import os

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ap = argparse.ArgumentParser()
ap.add_argument('--base', required=True)
ap.add_argument('--data', required=True)
ap.add_argument('--impact')
ap.add_argument('--out', required=True)
a = ap.parse_args()
d = json.load(open(a.data, encoding='utf-8'))
imp = json.load(open(a.impact, encoding='utf-8')) if a.impact else None

FONT = '맑은 고딕'
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F = lambda **k: Font(name=FONT, size=k.pop('size', 10), **k)
fill = lambda c: PatternFill('solid', start_color=c, end_color=c)
HEAD, INPUT = fill('1F4E78'), fill('FFF2CC')
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
JUDGE = {
    '법령과 다름': ('C00000', 'FCE4D6'),
    '판단 필요': ('9C5700', 'FFEB9C'),
    '수식 오류(영향 없음)': ('7030A0', 'E4DFEC'),
    '문구 보완': ('1F4E78', 'DDEBF7'),
    '일치': ('375623', 'E2EFDA'),
    '범위 밖': ('595959', 'F2F2F2'),
}

wb = load_workbook(a.base)
base_sheets = [ws.title for ws in wb.worksheets]
items = d['항목']

# ---------- 강사 셀에 메모 ----------
for it in items:
    if it['판정'] in ('일치', '범위 밖'):
        continue
    sh, cell = it['위치'].split('!')
    if sh not in wb.sheetnames:
        raise SystemExit(f'시트 없음: {it["위치"]}')
    text = it.get('메모') or f"[{it['판정']}] {it['조문']}: {it['차이']} → 법령대조 {it['번호']}"
    c = wb[sh][cell]
    old = c.comment.text + '\n---\n' if c.comment else ''
    cm = Comment(old + f"[법령대조 {it['번호']} · {it['판정']}]\n" + text, '법령대조')
    cm.width, cm.height = 320, 160
    c.comment = cm

# ---------- 법령대조 시트 ----------
ws = wb.create_sheet('법령대조', 0)
ws.sheet_view.showGridLines = False
ws['A1'] = d['제목']
ws['A1'].font = F(size=16, bold=True, color='1F4E78')
for i, (k, v) in enumerate([('기준 파일', d['기준 파일']), ('대조일', d['대조일']), ('방법', d['방법'])]):
    ws.cell(3 + i, 1, k).font = F(bold=True)
    ws.cell(3 + i, 2, v).font = F()
    ws.merge_cells(start_row=3 + i, start_column=2, end_row=3 + i, end_column=6)

headers = ['번호', '판정', '강사 파일 위치', '함께 볼 곳', '강사 처리', '조문', '법령 내용', '차이·이유',
           '영향(직원·금액)', '기존 대조표', '강사 확인', '결정', '처리', '메모']
widths = [6, 13, 15, 18, 34, 16, 32, 40, 36, 9, 13, 13, 6, 20]
first = 16
hr = first - 1
last = first + len(items) - 1
J, L, M = f'B{first}:B{last}', f'L{first}:L{last}', f'M{first}:M{last}'

ws['H3'] = '요약'
ws['H3'].font = F(bold=True)
summ = [(k, f'=COUNTIF({J},"{k}")') for k in JUDGE] + [
    ('결정 남은 것(다름·판단·오류·보완)', f'=COUNTIFS({J},"<>일치",{J},"<>범위 밖",{L},"미정")'),
    ('처리 남은 것', f'=COUNTIFS({J},"<>일치",{J},"<>범위 밖",{M},"☐")'),
]
for i, (k, fml) in enumerate(summ):
    r = 4 + i
    ws.cell(r, 8, k).font = F(color=JUDGE[k][0], bold=True) if k in JUDGE else F(bold=True)
    v = ws.cell(r, 9, fml)
    v.font, v.alignment, v.border = F(bold=True, size=11), CENTER, BORDER
    if k in JUDGE:
        v.fill = fill(JUDGE[k][1])

ws['K3'] = '쓰는 법·주의'
ws['K3'].font = F(bold=True)
notes = ['노란 칸(강사 확인·결정·처리·메모)만 입력한다.',
         '강사 파일 위치를 누르면 그 셀로 간다. 그 셀에 메모(빨간 세모)가 달려 있다.',
         f'강사 원본 시트: {", ".join(base_sheets)}'] + d.get('주의', [])
for i, t in enumerate(notes):
    ws.cell(4 + i, 11, '· ' + t).font = F(size=9, color='595959')

for j, (h, w) in enumerate(zip(headers, widths), start=1):
    c = ws.cell(hr, j, h)
    c.font, c.fill, c.alignment, c.border = F(bold=True, color='FFFFFF'), HEAD, CENTER, BORDER
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[hr].height = 30

kdv = DataValidation(type='list', formula1='"☐ 질문 전,↗ 질문함,☑ 답변 받음,－ 필요없음"', allow_blank=True)
ddv = DataValidation(type='list', formula1='"미정,강사 정답 유지,법령대로 수정,해당없음"', allow_blank=True)
pdv = DataValidation(type='list', formula1='"☐,☑"', allow_blank=True)
for dv in (kdv, ddv, pdv):
    ws.add_data_validation(dv)

for i, it in enumerate(items):
    r = first + i
    passive = it['판정'] in ('일치', '범위 밖')
    vals = [it['번호'], it['판정'], it['위치'], it.get('추가 위치', ''), it['강사 처리'], it['조문'], it['법령'],
            it['차이'], it['영향'], it.get('대조표', ''),
            '☐ 질문 전' if it['판정'] in ('법령과 다름', '수식 오류(영향 없음)') else '－ 필요없음',
            '해당없음' if passive else '미정', '☑' if passive else '☐', None]
    for j, v in enumerate(vals, start=1):
        c = ws.cell(r, j, v)
        c.border = BORDER
        c.font = F(bold=(j == 1))
        c.alignment = CENTER if j in (1, 2, 10, 11, 12, 13) else WRAP
        if j >= 11:
            c.fill = INPUT
    sh, cell = it['위치'].split('!')
    link = ws.cell(r, 3)
    link.hyperlink = f"#'{sh}'!{cell}"
    link.font = F(color='0563C1', underline='single')
    fg, bg = JUDGE.get(it['판정'], ('000000', 'FFFFFF'))
    ws.cell(r, 2).font = F(bold=True, color=fg)
    ws.cell(r, 2).fill = fill(bg)
    kdv.add(ws.cell(r, 11)); ddv.add(ws.cell(r, 12)); pdv.add(ws.cell(r, 13))
    longest = max(len(str(it.get(k, ''))) / max(widths[headers.index(h)] / 1.9, 1)
                  for k, h in (('강사 처리', '강사 처리'), ('법령', '법령 내용'), ('차이', '차이·이유'), ('영향', '영향(직원·금액)'),
                               ('추가 위치', '함께 볼 곳'), ('조문', '조문')))
    ws.row_dimensions[r].height = max(32, 15 * (int(longest) + 1) + 4)

ws.conditional_formatting.add(f'A{first}:N{last}', FormulaRule(
    formula=[f'AND($B{first}<>"일치",$B{first}<>"범위 밖",$M{first}="☑")'], fill=fill('F2F2F2'), font=Font(name=FONT, color='808080')))
ws.freeze_panes = f'C{first}'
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
    es['A2'] = f"근거: {imp.get('근거', '')}  (원. −는 환급, +는 추가납부. '바꾸면'의 값이며 강사 정답을 고친 것이 아니다)"
    es['A2'].font = F(size=9, color='595959')
    rows = imp['행']
    ef = 12
    el = ef + len(rows) - 1
    # 영향 JSON의 번호(A-1 등)를 이 파일 번호(K-n)로 이어 준다
    kmap = {}
    for it in items:
        for code in str(it.get('대조표', '')).replace('·', ',').split(','):
            code = code.strip()
            if code and code not in kmap:
                kmap[code] = it['번호']
    judge_of = {}
    for it in items:
        for code in str(it.get('대조표', '')).replace('·', ',').split(','):
            judge_of.setdefault(code.strip(), it['판정'])
    tot = imp.get('합계', {})
    es['A4'] = '합계가 어떻게 바뀌나'
    es['A4'].font = F(bold=True)
    summ = [
        ('지금 7명 합계 — 소득세 차감 (강사 정답)', tot.get('지금 소득세 차감')),
        (f'{kmap.get("A-1", "A-1")} 적용 시 — 소득세 차감', f'=E5+SUMIFS(H{ef}:H{el},A{ef}:A{el},"A-1",E{ef}:E{el},"소득세 차감징수")'),
        ('지금 7명 합계 — 지방 차감 (강사 정답)', tot.get('지금 지방 차감')),
        (f'{kmap.get("A-1", "A-1")} 적용 시 — 지방 차감', f'=E7+SUMIFS(H{ef}:H{el},A{ef}:A{el},"A-1",E{ef}:E{el},"지방 차감징수")'),
        (f'{kmap.get("B-1", "B-1")} 적용 시 — 지방 차감', f'=E7+SUMIFS(H{ef}:H{el},A{ef}:A{el},"B-1",E{ef}:E{el},"지방 차감징수")'),
    ]
    for i, (k, v) in enumerate(summ):
        r = 5 + i
        es.cell(r, 1, k).font = F()
        es.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = es.cell(r, 5, v)
        c.number_format = '+#,##0;-#,##0;0'
        c.font, c.alignment, c.border = F(bold=True), CENTER, BORDER
    es.cell(10, 1, '※ 두 항목을 함께 바꾸면 두 항목에 모두 걸린 직원의 지방소득세는 따로 다시 계산해야 한다(차이를 단순히 더하지 않는다).').font = F(size=9, color='C00000')
    eh = ['대조표', '번호', '판정', '성명', '구분', '강사 정답', '법령대로 바꾸면', '차이', '비고']
    ew = [8, 7, 13, 10, 16, 15, 15, 13, 46]
    for j, (h, w) in enumerate(zip(eh, ew), start=1):
        c = es.cell(ef - 1, j, h)
        c.font, c.fill, c.alignment, c.border = F(bold=True, color='FFFFFF'), HEAD, CENTER, BORDER
        es.column_dimensions[get_column_letter(j)].width = w
    for i, rw in enumerate(rows):
        r = ef + i
        jd = judge_of.get(rw['번호'], '')
        vals = [rw['번호'], kmap.get(rw['번호'], ''), jd, rw['성명'], rw['구분'], rw['지금'], rw['바뀌면'], f'=G{r}-F{r}', rw.get('비고', '')]
        for j, v in enumerate(vals, start=1):
            c = es.cell(r, j, v)
            c.border = BORDER
            c.font = F(bold=(j == 4))
            c.alignment = CENTER if j <= 5 else (WRAP if j == 9 else Alignment(horizontal='right', vertical='center'))
            if j in (6, 7, 8):
                c.number_format = '+#,##0;-#,##0;0'
        if jd in JUDGE:
            es.cell(r, 3).font = F(bold=True, color=JUDGE[jd][0])
            es.cell(r, 3).fill = fill(JUDGE[jd][1])
        es.row_dimensions[r].height = 30
    es.conditional_formatting.add(f'H{ef}:H{el}', FormulaRule(formula=[f'H{ef}>0'], font=Font(name=FONT, color='C00000', bold=True)))
    es.conditional_formatting.add(f'H{ef}:H{el}', FormulaRule(formula=[f'H{ef}<0'], font=Font(name=FONT, color='1F4E78', bold=True)))
    es.freeze_panes = f'A{ef}'
    es.auto_filter.ref = f'A{ef - 1}:I{el}'
    es.page_setup.orientation = 'landscape'
    es.page_setup.fitToWidth, es.page_setup.fitToHeight = 1, 0
    es.sheet_properties.pageSetUpPr.fitToPage = True

wb.active = 0
for s in wb.worksheets:
    s.sheet_view.tabSelected = (s.title == '법령대조')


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
