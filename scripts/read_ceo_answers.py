"""이전 '대표님 확인사항' 엑셀에 적힌 답변을 모아 md로 정리한다(엑셀은 읽기만 한다).

실행(작업 폴더에서):
  python scripts/read_ceo_answers.py --year-dir 업체/<업체명>/<연도>귀속 --until <기준 날짜 YYYYMMDD> --out <출력 md>

- <연도>귀속/ 아래 날짜 폴더 가운데 기준 날짜 이하인 폴더의 `대표님_확인사항*.xlsx`를 모두 읽는다.
  (대표님_확인사항.xlsx, _2.xlsx, _3.xlsx … 를 날짜·번호 순서로)
- 확인 칸이 '질문 전'이 아니거나, 답변·결과/확인일/다시 계산 가운데 하나라도 사람이 적은 행만 옮긴다.
- 같은 대상·주제가 여러 파일에 있으면 모두 적는다(아래쪽이 더 최근). 판단은 읽는 쪽(A·D)이 한다.
- 출력 md도 덮어쓰지 않는다. 같은 이름이 있으면 _2, _3 … 을 붙인다.
"""
import argparse
import glob
import os
import re

from openpyxl import load_workbook

ap = argparse.ArgumentParser()
ap.add_argument('--year-dir', required=True)
ap.add_argument('--until', required=True)
ap.add_argument('--out', required=True)
a = ap.parse_args()

NEW = '☐ 질문 전'
COLS = ['번호', '확인', '대상', '주제', '물어볼 것', '답에 따라 바뀌는 것', '묻는 곳', '기한',
        '답변·결과', '확인일', '다시 계산', '비고']


def version(p):
    m = re.search(r'_(\d+)\.xlsx$', os.path.basename(p))
    return int(m.group(1)) if m else 1


files = []
for dd in sorted(os.listdir(a.year_dir)):
    full = os.path.join(a.year_dir, dd)
    if re.fullmatch(r'\d{8}', dd) and dd <= a.until and os.path.isdir(full):
        fs = [f for f in glob.glob(os.path.join(full, '대표님_확인사항*.xlsx'))
              if not os.path.basename(f).startswith('~$')]
        files += [(dd, f) for f in sorted(fs, key=version)]


def fmt(v):
    if v is None:
        return ''
    if hasattr(v, 'strftime'):
        return v.strftime('%Y-%m-%d')
    return str(v).replace('\n', ' / ').replace('|', '｜').strip()


rows = []
for dd, f in files:
    ws = load_workbook(f, data_only=True)['확인사항']
    hdr = None
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and r[0] == '번호' and '답변·결과' in r:
                hdr = list(r)
            continue
        rec = dict(zip(hdr, r))
        no = rec.get('번호')
        if not no or not re.fullmatch(r'\d+-\d+', str(no)):
            continue  # 구분 머리 행 등
        # 비고는 만들 때 미리 채워지는 칸이라 사람이 적었는지 판단할 때는 보지 않는다.
        touched = rec.get('확인') not in (None, NEW) or any(
            fmt(rec.get(k)) for k in ('답변·결과', '확인일', '다시 계산'))
        if touched:
            rows.append((os.path.relpath(f, a.year_dir).replace('\\', '/'), rec))


def free_path(p):
    if not os.path.exists(p):
        return p
    stem, ext = os.path.splitext(p)
    n = 2
    while os.path.exists(f'{stem}_{n}{ext}'):
        n += 1
    return f'{stem}_{n}{ext}'


lines = ['# 이전 대표님 확인사항 답변 모음', '',
         f'- 연도 폴더: `{a.year_dir.replace(os.sep, "/")}`, 기준 날짜: {a.until}',
         f'- 읽은 파일: {len(files)}개' + (''.join(f'\n  - `{os.path.relpath(f, a.year_dir).replace(os.sep, "/")}`' for _, f in files) if files else ''),
         f'- 답변·표시가 있는 항목: {len(rows)}건',
         '- 출처 표기: 사실로 쓸 때는 "대표님 답변(<파일> <번호>, 확인일)"로 적는다. 답변이 모호하면 사실로 쓰지 말고 다시 확인 요청 대상으로 둔다.',
         '']
if rows:
    lines += ['| 파일 | 번호 | 확인 | 대상 | 주제 | 답변·결과 | 확인일 | 다시 계산 | 비고 |',
              '|---|---|---|---|---|---|---|---|---|']
    for f, rec in rows:
        lines.append('| ' + ' | '.join([f] + [fmt(rec.get(k)) for k in
                     ('번호', '확인', '대상', '주제', '답변·결과', '확인일', '다시 계산', '비고')]) + ' |')
else:
    lines.append('답변이 적힌 항목이 없다.')

out = free_path(a.out)
os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
with open(out, 'w', encoding='utf-8') as fh:
    fh.write('\n'.join(lines) + '\n')
print(out, f'(files={len(files)}, answered={len(rows)})')
