"""강사 정답 엑셀의 각 시트 안에 법령 대조 결과를 직접 표시한다(원본 파일은 읽기만 한다).

실행(작업 폴더에서):
  python scripts/mark_answer_law.py --base <강사 정답.xlsx> --spec <시트별대조.json> --out <결과.xlsx>

- 시트마다 표 오른쪽(start_col)에 '법령 판정 | 근거 조문 | 법령과 다른 점·확인 내용 | 체크' 칸을 붙인다.
- 법령과 다르거나 확인이 필요한 셀은 그 셀 자체에 색을 칠하고 메모를 단다.
- 강사 파일의 기존 값·수식은 바꾸지 않는다(새 칸·색·메모만 더한다). 시트를 새로 만들지 않는다.
- 기존 파일은 절대 덮어쓰지 않는다. 같은 이름이 있으면 <이름>_2.xlsx, _3.xlsx … 로 새로 만든다.

spec JSON: {"시트": {시트명: {"header_row": n, "start_col": "J",
                              "rows": {"행": [판정, 조문, 내용]}, "cells": {"셀": 판정}}}}
판정: 일치 / 법령과 다름 / 판단 필요 / 수식 오류 / 보완 필요 / 미확인 / 범위 밖
"""
import argparse
import json
import os

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ap = argparse.ArgumentParser()
ap.add_argument('--base', required=True)
ap.add_argument('--spec', required=True)
ap.add_argument('--out', required=True)
a = ap.parse_args()
spec = json.load(open(a.spec, encoding='utf-8'))

FONT = '맑은 고딕'
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F = lambda **k: Font(name=FONT, size=k.pop('size', 9), **k)
fill = lambda c: PatternFill('solid', start_color=c, end_color=c)
JUDGE = {  # 글자색, 배경색(판정 칸·칠할 셀)
    '법령과 다름': ('C00000', 'FFC7CE'),
    '판단 필요': ('9C5700', 'FFEB9C'),
    '수식 오류': ('7030A0', 'E4DFEC'),
    '보완 필요': ('1F4E78', 'DDEBF7'),
    '미확인': ('595959', 'EDEDED'),
    '범위 밖': ('808080', 'F2F2F2'),
    '일치': ('375623', 'E2EFDA'),
}
ACTION = {'법령과 다름', '판단 필요', '수식 오류', '보완 필요', '미확인'}
HEAD = ['법령 판정', '근거 조문', '법령과 다른 점 · 확인 내용', '체크']
WIDTH = [11, 22, 62, 6]

wb = load_workbook(a.base)
counts = {}
for sname, sp in spec['시트'].items():
    if sname not in wb.sheetnames:
        raise SystemExit(f'시트 없음: {sname}')
    ws = wb[sname]
    c0 = column_index_from_string(sp['start_col'])
    hr = sp['header_row']
    # 새 칸이 강사 내용을 덮지 않는지 확인
    for r in [hr] + [int(x) for x in sp['rows']]:
        for j in range(4):
            if ws.cell(r, c0 + j).value not in (None, ''):
                raise SystemExit(f'{sname}!{get_column_letter(c0 + j)}{r}에 이미 값이 있음 — start_col을 바꿔야 함')
    for j, (h, w) in enumerate(zip(HEAD, WIDTH)):
        c = ws.cell(hr, c0 + j, h)
        c.font = F(bold=True, color='FFFFFF', size=10)
        c.fill = fill('7F6000')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BORDER
        ws.column_dimensions[get_column_letter(c0 + j)].width = w
    dv = DataValidation(type='list', formula1='"☐,☑,－"', allow_blank=True)
    ws.add_data_validation(dv)
    for rs, (judge, law, note) in sp['rows'].items():
        r = int(rs)
        counts[judge] = counts.get(judge, 0) + 1
        fg, bg = JUDGE[judge]
        vals = [judge, law, note, '☐' if judge in ACTION else '－']
        for j, v in enumerate(vals):
            c = ws.cell(r, c0 + j, v)
            c.border = BORDER
            c.font = F(bold=(j == 0), color=fg if j == 0 else '000000')
            c.alignment = Alignment(horizontal='center' if j in (0, 3) else 'left', vertical='top', wrap_text=True)
            if j == 0:
                c.fill = fill(bg)
        dv.add(ws.cell(r, c0 + 3))
        lines = max(1, -(-len(note) // 52), -(-len(law) // 18))
        need = 13 * lines + 3
        cur = ws.row_dimensions[r].height
        if cur is None or cur < need:
            ws.row_dimensions[r].height = need
    for ref, judge in sp.get('cells', {}).items():
        c = ws[ref]
        fg, bg = JUDGE[judge]
        c.fill = fill(bg)
        row_note = sp['rows'].get(str(c.row))
        text = f"[법령 대조 · {judge}]\n" + (f"{row_note[1]}: {row_note[2]}" if row_note else '')
        old = c.comment.text + '\n---\n' if c.comment else ''
        cm = Comment(old + text, '법령대조')
        cm.width, cm.height = 360, 180
        c.comment = cm

# 안내 시트 맨 아래에 표시 방법 설명
if '안내' in wb.sheetnames:
    ws = wb['안내']
    r = ws.max_row + 2
    lines = ['[법령 대조 표시] 2026-11-14, 법령 조회 서버 조문 원문 기준. 강사 값·수식은 그대로 두고 표시만 더함.',
             '· 각 시트 표 오른쪽 "법령 판정 | 근거 조문 | 법령과 다른 점 · 확인 내용 | 체크" 칸을 본다.',
             '· 칠한 셀: 빨강 = 법령과 다름, 노랑 = 판단 필요, 보라 = 수식 오류, 파랑 = 보완 필요(이번 금액 영향 없음). 셀 메모에 이유가 있다.',
             '· 체크 칸: ☐ 아직 / ☑ 처리함 / － 할 일 없음(일치·범위 밖)',
             '· 집계: ' + ', '.join(f'{k} {v}' for k, v in sorted(counts.items(), key=lambda x: list(JUDGE).index(x[0])))]
    for i, t in enumerate(lines):
        c = ws.cell(r + i, 1, t)
        c.font = F(bold=(i == 0), size=10, color='7F6000' if i == 0 else '000000')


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
print(out, counts)
