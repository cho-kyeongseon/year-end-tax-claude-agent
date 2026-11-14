"""연말정산 작업 현황 대시보드를 HTML 파일 하나로 만든다(USB에서 더블클릭으로 열림, 인터넷 불필요).

실행(작업 폴더에서) — 모든 업체를 한 화면에(권장):
  python scripts/make_dashboard.py --all --replace
  → 연말정산 폴더 바로 아래 연말정산_작업현황.html 을 다시 만든다.
    업체/ 아래 업체마다, 귀속연도마다 가장 최근 날짜 폴더(= 그 연도의 최종본) 하나씩 넣는다.
    화면 위에서 업체와 귀속연도를 눌러 바꾼다(선택은 주소 #업체|연도 로 남아 새로고침해도 유지).
  한 업체·한 날짜만: --folder 업체/<업체명>/<연도>귀속/<날짜> (→ 연말정산_작업현황_<업체명>.html)

읽는 것(<날짜>/팀작업결과물/ 기준)
- 단계 상태: 00_진행상태.json(진행자가 단계마다 기록). 없거나 빠진 단계는 산출물 파일이 있는지로 추정한다.
- 직원별 결과: 02_B_계산결과.json
- 남은 확인 사항: <날짜>/대표님_확인사항*.xlsx 중 번호가 가장 큰 파일(_2, _3 …).
  확인 칸이 '확인됨'·'해당없음'이면 끝난 것으로 본다.
- 법령 체크: 03_C_법령체크*.xlsx('법령대조' 시트)와 03_C_정답_법령체크*.xlsx(시트마다 '법령 판정' 칸).
  없으면 --law 로 준 파일들(예: 법령대조_2026귀속.xlsx, 마루리빙_강사용_정답_법령체크.xlsx)을 읽는다.
  '법령과 다름'·'판단 필요'·'수식 오류'만 모으고 같은 조문은 하나로 합친다.

--data <폴더> 를 주면 예전처럼 steps.json·results.json·issues.json 을 읽는다.

- 외부 라이브러리 없이 그린다. 데이터는 HTML 안에 넣는다. 열어 둔 화면은 60초마다 스스로 새로고침한다.
- 직원 이름·금액이 들어가므로 결과 HTML은 GitHub에 올리지 않는다(.gitignore: 연말정산_작업현황_*.html).
- 대시보드는 보기 전용(사람이 적는 칸이 없음)이라 --replace 를 주면 같은 파일을 다시 만든다.
  --replace 가 없으면 기존 파일을 두고 _2, _3 … 으로 새로 만든다. 엑셀·메모처럼 사람이 적는 파일에는 쓰지 않는다.
"""
import argparse
import glob
import html
import json
import os
import re
from datetime import datetime

ap = argparse.ArgumentParser()
ap.add_argument('--all', action='store_true', help='업체/ 아래 모든 업체·귀속연도(연도마다 가장 최근 날짜)를 한 화면에')
ap.add_argument('--folder', help='업체/<업체명>/<연도>귀속/<날짜> 하나만')
ap.add_argument('--base', help='--all 이 훑을 업체 폴더(기본: 작업 폴더의 업체/). 시험용')
ap.add_argument('--data', help='steps·results·issues JSON 폴더(예전 방식)')
ap.add_argument('--law', nargs='*', default=[], help='법령 체크 엑셀(팀작업결과물에 없을 때)')
ap.add_argument('--title')
ap.add_argument('--sub', default='')
ap.add_argument('--out')
ap.add_argument('--replace', action='store_true', help='보기 전용 대시보드라 같은 파일을 다시 만든다')
a = ap.parse_args()
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CLOSED = ['확인됨', '해당없음', '답변 받음', '필요없음', '처리함']

STEPS = [  # (키, 단계, 담당, 하는 일, 산출물 표시, 완료 판단 파일(팀작업결과물 기준 glob))
    ('준비', '0. 준비', '진행자', '업체·연도·기준 날짜 확인, 자료 묶기, 이전 확인사항 답변 모으기', '00_이전_확인사항_답변.md', []),
    ('A', '1. 자료 정리', 'A', '직원별 자료 구분, 빠진 자료 표시', '01_A_직원별자료.md', ['01_A_직원별자료.md']),
    ('B', '2. 계산', 'B', '연말정산 계산, 원천징수영수증 초안', '02_B_계산결과·06_원천징수영수증', ['02_B_계산결과.json']),
    ('C', '3. 세법 검토', 'C', '독립 재계산, 세법 요건 검토', '03_C_검토의견.md', ['03_C_검토의견.md']),
    ('법령', '3-2. 법령 체크', 'C', '법령 조회 서버로 기준·처리·정답 엑셀을 조문 원문과 대조', '03_C_법령체크·정답_법령체크', ['03_C_법령체크*']),
    ('D', '4. 최종 보고', 'D', '산출물 교차 확인, 보고서, 대표님 확인사항 엑셀', '04_D_최종보고.md·대표님_확인사항.xlsx', ['04_D_최종보고.md']),
    ('컨펌', '컨펌', '사용자', '보고서 보고 컨펌 여부 결정', '-', []),
    ('메일', '5. 메일 초안', 'A', '직원별 메일 초안과 첨부(발송 안 함)', '05_A_메일/', ['05_A_메일/발송목록.md']),
    ('제출물', '6. 제출물', '진행자', '최종본을 제출물 폴더로 복사, 원본과 대조', '<날짜>/제출물/', ['../제출물/00_최종보고.md']),
]


def mtime(p):
    return datetime.fromtimestamp(os.path.getmtime(p)).strftime('%m-%d %H:%M')


def version_key(p):
    m = re.search(r'_(\d+)\.xlsx$', os.path.basename(p))
    return int(m.group(1)) if m else 1


def latest(pattern):
    fs = [f for f in glob.glob(pattern) if not os.path.basename(f).startswith('~$')]
    return sorted(fs, key=version_key)[-1] if fs else None


def law_key(text):
    m = re.search(r'§\s*\d+(?:의\d+)?[①-⑳]?', text or '')
    return m.group(0).replace(' ', '') if m else (text or '')[:30]


def read_law(files):
    """법령 체크 엑셀들에서 '법령과 다름'·'판단 필요'·'수식 오류'를 조문별로 하나씩 모은다."""
    from openpyxl import load_workbook
    items = {}
    for f in files:
        wb = load_workbook(f, data_only=True)
        for ws in wb.worksheets:
            found = None
            for r in ws.iter_rows(max_row=30):
                for c in r:
                    if c.value in ('판정', '법령 판정'):
                        found = c
                        break
                if found:
                    break
            if not found:
                continue
            hr, c0 = found.row, found.column
            hdr = {ws.cell(hr, j).value: j for j in range(1, ws.max_column + 1) if ws.cell(hr, j).value}
            get = lambda row, *names: next((ws.cell(row, hdr[n]).value for n in names if n in hdr), None)
            for row in range(hr + 1, ws.max_row + 1):
                judge = ws.cell(row, c0).value
                if judge not in ('법령과 다름', '판단 필요', '수식 오류'):
                    continue
                law = str(get(row, '조문', '근거 조문') or '')
                text = str(get(row, '왜 다른가', '차이·이유', '법령과 다른 점 · 확인 내용') or '')
                what = str(get(row, '항목') or '') or text.split('. ')[0][:70]
                eff = str(get(row, '영향', '영향(직원·금액)') or '')
                decided = (get(row, '결정') not in (None, '미정')) or (get(row, '처리', '체크') == '☑')
                k = law_key(law)
                prio = 2 if ws.title == '연말정산' else (1 if '항목' in hdr else 0)
                if k in items and items[k]['_p'] >= prio:
                    items[k]['done'] = items[k]['done'] or decided
                    continue
                items[k] = {'_p': prio, 'done': decided or items.get(k, {}).get('done', False), '판정': judge,
                            '조문': law, '항목': what, '바뀌는 것': eff or text}
    out = []
    for i, v in enumerate(items.values(), start=1):
        out.append({'번호': f'L-{i}', '구분': '법령 체크', '대상': v['판정'], '항목': f"{v['항목']} ({v['조문']})",
                    '묻는 곳': '강사·내부 결정', '소득세 변화': None, '바뀌는 것': v['바뀌는 것'],
                    '상태': '처리함' if v['done'] else '미정'})
    return out


def from_folder(folder):
    from openpyxl import load_workbook
    folder = os.path.normpath(folder)
    T = os.path.join(folder, '팀작업결과물')
    date = os.path.basename(folder)
    year = os.path.basename(os.path.dirname(folder)).replace('귀속', '')
    company = os.path.basename(os.path.dirname(os.path.dirname(folder)))
    rec = {}
    pj = os.path.join(T, '00_진행상태.json')
    if os.path.exists(pj):
        rec = json.load(open(pj, encoding='utf-8'))
    steps = []
    for n, (key, name, who, what, outname, files) in enumerate(STEPS, start=1):
        st, memo = '대기', ''
        hit = [g for f in files for g in glob.glob(os.path.join(T, f))]
        if hit:
            st, memo = '완료', '파일 ' + mtime(max(hit, key=os.path.getmtime))
        elif key == '준비' and os.path.isdir(T):
            st = '완료'
        elif key == '법령' and (glob.glob(os.path.join(T, '07_법령재검토*.md')) or a.law):
            st, memo = '수동 처리', '팀 단계 대신 직접 대조함'
        if key in rec:
            st = rec[key].get('상태', st)
            memo = ' · '.join(x for x in [rec[key].get('시각', ''), rec[key].get('메모', '')] if x) or memo
        steps.append({'순서': n, '단계': name, '담당': who, '하는 일': what, '산출물': outname.replace('<날짜>', date),
                      '상태': st, '메모': memo})
    results = []
    bj = os.path.join(T, '02_B_계산결과.json')
    if os.path.exists(bj):
        b = json.load(open(bj, encoding='utf-8'))
        for name, e in b.get('직원', {}).items():
            it = e.get('항목', {})
            results.append({'성명': name, '구분': str(e.get('구분', '')).split('(')[0], '적용': e.get('적용방식', ''),
                            '결정세액': it.get('(71)결정세액', 0), '소득세 차감': it.get('(75)차감징수세액', 0),
                            '지방 차감': it.get('지방소득세_차감징수세액', 0)})
    issues = []
    ck = latest(os.path.join(folder, '대표님_확인사항*.xlsx'))
    if ck:
        ws = load_workbook(ck, data_only=True)['확인사항']
        hdr, group = None, ''
        for r in ws.iter_rows(values_only=True):
            if hdr is None:
                if r and r[0] == '번호':
                    hdr = list(r)
                continue
            if not r[0]:
                continue
            if not re.fullmatch(r'\d+-\d+', str(r[0])):
                group = re.sub(r'^\d+\.\s*', '', str(r[0])).split('(')[0].strip()
                group = {'대표님을 통해 직원에게 받을 자료': '직원 자료'}.get(group, group)
                continue
            if '거래처가 아닌' in group:
                continue  # 강사·기준 판단은 법령 체크 쪽에서 본다
            d = dict(zip(hdr, r))
            issues.append({'번호': d['번호'], '구분': group, '대상': d.get('대상') or '', '항목': d.get('주제') or '',
                           '묻는 곳': d.get('묻는 곳') or '', '소득세 변화': None,
                           '바뀌는 것': str(d.get('답에 따라 바뀌는 것') or '').split('\n')[0],
                           '상태': re.sub(r'^\W+', '', str(d.get('확인') or '질문 전')).strip()})
    lawfiles = sorted(glob.glob(os.path.join(T, '03_C_법령체크*.xlsx')) + glob.glob(os.path.join(T, '03_C_정답_법령체크*.xlsx')))
    if not lawfiles and a.folder:  # 한 폴더만 만들 때만 --law 로 준 파일을 쓴다(연도가 섞이지 않게)
        lawfiles = list(a.law)
        if lawfiles and steps[4]['상태'] == '대기':
            steps[4].update({'상태': '수동 처리', '메모': '팀 단계 대신 직접 대조함'})
    issues += read_law(lawfiles) if lawfiles else []
    sub = (f'{date} 자료 기준 · 확인사항: {os.path.basename(ck) if ck else "없음"}'
           f' · 법령: {", ".join(os.path.basename(f) for f in lawfiles) or "없음"}')
    return {'업체': company, '연도': year, '날짜': date, 'sub': sub, 'steps': steps, 'results': results, 'issues': issues}


def latest_folders(base):
    """업체/<업체명>/<연도>귀속/<날짜>/ 중 연도마다 가장 최근 날짜 폴더 하나씩(팀작업결과물이 있는 것)."""
    out = []
    for comp in sorted(os.listdir(base)):
        cdir = os.path.join(base, comp)
        if not os.path.isdir(cdir):
            continue
        for ydir in sorted(os.listdir(cdir)):
            if not re.fullmatch(r'\d{4}귀속', ydir):
                continue
            dates = [d for d in os.listdir(os.path.join(cdir, ydir))
                     if re.fullmatch(r'\d{8}', d) and os.path.isdir(os.path.join(cdir, ydir, d, '팀작업결과물'))]
            if dates:
                out.append(os.path.join(cdir, ydir, max(dates)))
    return out


if a.all:
    folders = latest_folders(a.base or os.path.join(ROOT, '업체'))
    if not folders:
        raise SystemExit('업체/<업체명>/<연도>귀속/<날짜>/팀작업결과물 이 하나도 없다')
    SETS = [from_folder(f) for f in folders]
    TITLE = a.title or '연말정산 작업 현황'
    OUT = a.out or os.path.join(ROOT, '연말정산_작업현황.html')
elif a.folder:
    SETS = [from_folder(a.folder)]
    TITLE = a.title or '연말정산 작업 현황'
    OUT = a.out or os.path.join(ROOT, f'연말정산_작업현황_{SETS[0]["업체"]}.html')
elif a.data:
    load = lambda n: json.load(open(os.path.join(a.data, n), encoding='utf-8'))
    if not (a.title and a.out):
        raise SystemExit('--data 방식은 --title 과 --out 이 필요하다')
    SETS = [{'업체': a.title, '연도': '', '날짜': '', 'sub': a.sub, 'steps': load('steps.json'),
             'results': load('results.json'), 'issues': load('issues.json')}]
    TITLE, OUT = a.title, a.out
else:
    raise SystemExit('--all, --folder, --data 중 하나가 필요하다')
SUB = a.sub
data = {'sets': SETS, 'closed': CLOSED, 'made': datetime.now().strftime('%Y-%m-%d %H:%M')}
# </script>가 데이터 안에 있어도 스크립트가 끝나지 않게
payload = json.dumps(data, ensure_ascii=False).replace('</', '<\\/')

PAGE = r"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<style>
/* 단계 카드 + 요약 카드 + 표. 색은 토큰으로만 */
:root {
  --bg: #f6f7f5; --panel: #ffffff; --fg: #1d2420; --muted: #5d6a63; --line: #d9dfdb;
  --ok: #2e7d4f; --warn: #b26a00; --bad: #c0392b; --info: #2f5f8f; --soft: #eef1ef;
  --font: "Malgun Gothic", "맑은 고딕", "Apple SD Gothic Neo", "Noto Sans KR", system-ui, sans-serif;
  color-scheme: light;
}
@media (prefers-color-scheme: dark) { :root {
  --bg: #141816; --panel: #1c211e; --fg: #e6ebe8; --muted: #9aa7a0; --line: #2f3833;
  --ok: #5cc68a; --warn: #e3a447; --bad: #ef7a6c; --info: #7fb0e0; --soft: #232a26; color-scheme: dark; } }
* { box-sizing: border-box; }
body { margin: 0; background: var(--bg); color: var(--fg); font-family: var(--font); font-size: 14px; line-height: 1.5; }
.wrap { max-width: 1180px; margin: 0 auto; padding: 28px max(16px, 3vw) 48px; display: flex; flex-direction: column; gap: 28px; }
h1 { font-size: 26px; font-weight: 600; margin: 0 0 4px; letter-spacing: -0.01em; }
h2 { font-size: 17px; font-weight: 600; margin: 0 0 4px; }
.sub, .why, .foot { color: var(--muted); font-size: 12.5px; }
.why { margin: 0 0 12px; max-width: 78ch; }
.take { margin: 10px 0 0; max-width: 72ch; font-size: 15px; }
.take b, .num, td.n { font-variant-numeric: tabular-nums; }
.tiles { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; }
.tile { background: var(--panel); border: 1px solid var(--line); border-radius: 10px; padding: 16px; display: flex; flex-direction: column; gap: 4px; min-width: 0; }
.tile .lab { font-size: 12px; color: var(--muted); letter-spacing: .02em; }
.tile .num { font-size: 26px; font-weight: 600; }
.tile .note { font-size: 12px; color: var(--muted); }
.flow { list-style: none; margin: 0; padding: 0; display: grid; grid-template-columns: repeat(auto-fill, minmax(215px, 1fr)); gap: 10px; }
.step { background: var(--panel); border: 1px solid var(--line); border-top: 4px solid var(--line); border-radius: 10px; padding: 12px; display: flex; flex-direction: column; gap: 5px; min-width: 0; }
.step.st-done { border-top-color: var(--ok); } .step.st-wait { border-top-color: var(--warn); } .step.st-manual { border-top-color: var(--muted); }
.step .top { display: flex; justify-content: space-between; gap: 8px; align-items: baseline; }
.step .name { font-weight: 600; }
.step .who, .step .out { font-size: 12px; color: var(--muted); overflow-wrap: anywhere; }
.step .what, .step .memo { font-size: 12.5px; }
.chip { display: inline-block; font-size: 11.5px; padding: 1px 8px; border-radius: 999px; border: 1px solid currentColor; white-space: nowrap; }
.c-done { color: var(--ok); } .c-wait { color: var(--warn); } .c-manual { color: var(--muted); }
.two { display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 20px; align-items: start; }
.bars { display: flex; flex-direction: column; gap: 6px; min-width: 0; }
.bar { display: grid; grid-template-columns: 52px 1fr 1fr; align-items: center; gap: 0; font-size: 12.5px; }
.bar .nm { color: var(--muted); }
.bar .neg, .bar .pos { height: 22px; position: relative; }
.bar .neg { border-right: 1px solid var(--muted); }
.bar .fill { position: absolute; top: 3px; bottom: 3px; border-radius: 3px; }
.bar .neg .fill { right: 0; background: var(--ok); }
.bar .pos .fill { left: 0; background: var(--bad); }
.bar .lbl { position: absolute; top: 50%; transform: translateY(-50%); white-space: nowrap; font-variant-numeric: tabular-nums; font-size: 12px; }
.tablewrap { overflow-x: auto; min-width: 0; }
table { width: 100%; border-collapse: collapse; font-size: 12.5px; background: var(--panel); border: 1px solid var(--line); border-radius: 10px; }
th { text-align: left; color: var(--muted); font-weight: 600; border-bottom: 1px solid var(--line); padding: 7px 9px; white-space: nowrap; background: var(--soft); }
td { border-bottom: 1px solid var(--line); padding: 7px 9px; vertical-align: top; }
tr:last-child td { border-bottom: 0; }
td.n, th.n { text-align: right; white-space: nowrap; }
.up { color: var(--bad); } .down { color: var(--ok); } .zero { color: var(--muted); }
.filter { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 10px; }
.filter button { font: inherit; font-size: 12.5px; padding: 4px 12px; border-radius: 999px; border: 1px solid var(--line); background: var(--panel); color: var(--fg); cursor: pointer; }
.filter button[aria-pressed="true"] { background: var(--fg); color: var(--bg); border-color: var(--fg); }
.filter button:focus-visible { outline: 2px solid var(--info); outline-offset: 2px; }
.pick { display: flex; flex-direction: column; gap: 8px; margin: 14px 0 6px; padding: 12px 14px; background: var(--panel); border: 1px solid var(--line); border-radius: 10px; }
.pickrow { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
.pl { font-size: 12px; color: var(--muted); width: 56px; flex: none; }
.seg { display: flex; gap: 6px; flex-wrap: wrap; }
.seg button { font: inherit; font-size: 13px; padding: 5px 14px; border-radius: 8px; border: 1px solid var(--line); background: var(--bg); color: var(--fg); cursor: pointer; display: inline-flex; gap: 6px; align-items: baseline; }
.seg button small { font-size: 11px; color: var(--muted); }
.seg button[aria-pressed="true"] { background: var(--fg); color: var(--bg); border-color: var(--fg); }
.seg button[aria-pressed="true"] small { color: var(--bg); opacity: .75; }
.seg button:focus-visible { outline: 2px solid var(--info); outline-offset: 2px; }
h2.cur { font-size: 20px; margin: 10px 0 2px; }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>__TITLE__</h1>
    <div class="sub">만든 시각 <span id="made"></span> · 열어 두면 60초마다 새로고침해요</div>
    <nav class="pick" aria-label="업체와 귀속연도 고르기">
      <div class="pickrow"><span class="pl">업체</span><div class="seg" id="pick-company"></div></div>
      <div class="pickrow"><span class="pl">귀속연도</span><div class="seg" id="pick-year"></div></div>
    </nav>
    <h2 class="cur" id="cur"></h2>
    <div class="sub" id="cursub"></div>
    <p class="take" id="take"></p>
  </header>
  <section class="tiles" id="tiles"></section>
  <section>
    <h2>작업 흐름</h2>
    <p class="why">/연말정산을 실행하면 이 순서로 진행돼요. 위 색 띠는 이번 자료의 상태예요. 초록은 완료, 노랑은 사용자 차례, 회색은 팀 단계 대신 직접 처리한 것이에요.</p>
    <ol class="flow" id="flow"></ol>
  </section>
  <section>
    <h2>직원별 정산 결과</h2>
    <p class="why">소득세 차감징수세액이에요. 오른쪽(빨강)은 추가납부, 왼쪽(초록)은 환급이에요.</p>
    <div class="two">
      <div class="bars" id="bars" role="img" aria-label="직원별 소득세 차감징수세액 막대그래프"></div>
      <div class="tablewrap"><table><thead><tr><th>성명</th><th>구분</th><th>적용</th><th class="n">결정세액</th><th class="n">소득세 차감</th><th class="n">지방 차감</th></tr></thead><tbody id="rtable"></tbody></table></div>
    </div>
  </section>
  <section>
    <h2>남은 확인 사항</h2>
    <p class="why">대표님 확인사항 엑셀(가장 최근 파일)과 법령 체크 엑셀에서 읽어요. 엑셀의 확인 칸을 '확인됨'이나 '해당없음'으로, 법령 체크의 결정·처리 칸을 바꾸면 여기서도 끝난 것으로 표시돼요. 금액의 +는 더 내는 것, −는 덜 내는 것이에요.</p>
    <div class="filter" id="filter"></div>
    <div class="tablewrap"><table><thead><tr><th>번호</th><th>구분</th><th>대상</th><th>항목</th><th>묻는 곳</th><th>답에 따라 바뀌는 것</th><th>상태</th></tr></thead><tbody id="itable"></tbody></table></div>
  </section>
  <p class="foot">USB 팀작업결과물(B 계산결과, 대표님 확인사항 엑셀, 법령 체크 엑셀, 진행상태)을 읽어 만든 화면이에요. /연말정산이 단계마다 다시 만들고, 엑셀에 답을 적은 뒤에는 "대시보드 갱신"이라고 말하면 다시 만들어요. 직원 이름과 금액이 들어 있어 GitHub에는 올리지 않아요.</p>
</div>
<script id="data" type="application/json">__DATA__</script>
<script>
(function () {
  var D = JSON.parse(document.getElementById('data').textContent);
  var fmt = function (v) { return Math.abs(v).toLocaleString('ko-KR'); };
  var sgn = function (v) { return (v > 0 ? '+' : v < 0 ? '−' : '') + fmt(v); };
  var cls = function (v) { return v == null ? 'zero' : v > 0 ? 'up' : v < 0 ? 'down' : 'zero'; };
  var el = function (tag, c, t) { var e = document.createElement(tag); if (c) e.className = c; if (t != null) e.textContent = t; return e; };
  var $ = function (id) { return document.getElementById(id); };
  var stCls = { '완료': 'done', '대기': 'wait', '진행 중': 'wait', '수동 처리': 'manual', '건너뜀': 'manual' };
  var closed = D.closed || ['확인됨', '해당없음'];
  var isOpen = function (r) { return closed.indexOf(r['상태']) < 0; };
  var sets = D.sets || [];
  var companies = Array.from(new Set(sets.map(function (s) { return s['업체']; })));
  var yearsOf = function (c) { return sets.filter(function (s) { return s['업체'] === c; }).map(function (s) { return s['연도']; }).sort().reverse(); };
  var find = function (c, y) { return sets.find(function (s) { return s['업체'] === c && s['연도'] === y; }); };
  var nowStep = function (s) {
    var st = s.steps.slice().sort(function (x, y) { return x['순서'] - y['순서']; });
    var cur = st.find(function (x) { return x['상태'] !== '완료' && x['상태'] !== '수동 처리' && x['상태'] !== '건너뜀'; });
    return cur ? cur['단계'] : '최종본';
  };

  // 선택: 주소 #업체|연도 → 저장해 둔 값 → 첫 업체의 가장 최근 연도
  var sel = { c: null, y: null, kind: '전체' };
  function readHash() {
    var h = decodeURIComponent((location.hash || '').slice(1)).split('|');
    if (h[0] && companies.indexOf(h[0]) >= 0) { sel.c = h[0]; sel.y = yearsOf(h[0]).indexOf(h[1]) >= 0 ? h[1] : yearsOf(h[0])[0]; return true; }
    return false;
  }
  var saved = null;
  try { saved = JSON.parse(localStorage.getItem('ys-pick') || 'null'); } catch (e) { saved = null; }
  if (!readHash()) {
    if (saved && companies.indexOf(saved.c) >= 0) { sel.c = saved.c; sel.y = yearsOf(saved.c).indexOf(saved.y) >= 0 ? saved.y : yearsOf(saved.c)[0]; }
    else { sel.c = companies[0]; sel.y = sel.c ? yearsOf(sel.c)[0] : null; }
  }
  // 지난번에 본 뒤로 그 업체에 새 귀속연도가 생겼으면 새 연도부터 보여 준다
  var seen = (saved && saved.seen) || {};
  if (sel.c && seen[sel.c] && yearsOf(sel.c)[0] > seen[sel.c]) { sel.y = yearsOf(sel.c)[0]; }
  function remember() {
    companies.forEach(function (c) { seen[c] = yearsOf(c)[0]; });
    try { localStorage.setItem('ys-pick', JSON.stringify({ c: sel.c, y: sel.y, seen: seen })); } catch (e) { /* 저장 못 해도 화면은 그대로 */ }
    if (sel.c) history.replaceState(null, '', '#' + encodeURIComponent(sel.c + '|' + sel.y));
  }
  function choose(c, y) {
    sel.c = c; sel.y = y || yearsOf(c)[0]; sel.kind = '전체';
    remember();
    render();
  }
  window.addEventListener('hashchange', function () { if (readHash()) { remember(); render(); } });

  function drawPickers() {
    var pc = $('pick-company'); pc.replaceChildren();
    companies.forEach(function (c) {
      var latest = find(c, yearsOf(c)[0]);
      var b = el('button'); b.type = 'button';
      b.append(document.createTextNode(c), el('small', '', yearsOf(c)[0] + ' · ' + nowStep(latest)));
      b.setAttribute('aria-pressed', String(c === sel.c));
      b.addEventListener('click', function () { choose(c); });
      pc.append(b);
    });
    var py = $('pick-year'); py.replaceChildren();
    (sel.c ? yearsOf(sel.c) : []).forEach(function (y) {
      var s = find(sel.c, y);
      var b = el('button'); b.type = 'button';
      b.append(document.createTextNode(y + '년'), el('small', '', s['날짜'] + ' 최종'));
      b.setAttribute('aria-pressed', String(y === sel.y));
      b.addEventListener('click', function () { choose(sel.c, y); });
      py.append(b);
    });
  }

  function render() {
    drawPickers();
    ['tiles', 'flow', 'bars', 'rtable', 'filter', 'itable'].forEach(function (id) { $(id).replaceChildren(); });
    var S = find(sel.c, sel.y);
    if (!S) { $('cur').textContent = '업체 자료가 없어요'; $('take').textContent = '업체/<업체명>/<연도>귀속/<날짜>/팀작업결과물 폴더가 생기면 여기에 나타나요.'; return; }
    $('cur').textContent = S['업체'] + (S['연도'] ? ' · ' + S['연도'] + '년 귀속' : '');
    $('cursub').textContent = S.sub || '';
    document.title = S['업체'] + ' ' + S['연도'] + ' 연말정산 작업 현황';

    var steps = S.steps.slice().sort(function (x, y) { return x['순서'] - y['순서']; });
    var done = steps.filter(function (s) { return s['상태'] === '완료' || s['상태'] === '수동 처리' || s['상태'] === '건너뜀'; }).length;
    var cur = steps.find(function (s) { return s['상태'] !== '완료' && s['상태'] !== '수동 처리' && s['상태'] !== '건너뜀'; });
    var R = S.results, I = S.issues;
    var sum = R.reduce(function (t, r) { return t + r['소득세 차감']; }, 0);
    var up = R.filter(function (r) { return r['소득세 차감'] > 0; }).length;
    var down = R.filter(function (r) { return r['소득세 차감'] < 0; }).length;
    var open = I.filter(isOpen);
    var law = open.filter(function (r) { return r['구분'] === '법령 체크'; }).length;

    $('take').textContent = '작업 ' + steps.length + '단계 중 ' + done + '단계가 끝났고, ' +
      (cur ? '지금은 ' + cur['단계'] + ' 단계예요. ' : '모든 단계가 끝난 최종본이에요. ') +
      (R.length ? '직원 ' + R.length + '명의 소득세 차감징수 합계는 ' + sgn(sum) + '원이고, ' : '아직 계산 결과가 없고, ') +
      '확인할 것이 ' + open.length + '건 남아 있어요.';

    [['소득세 차감징수 합계', R.length ? sgn(sum) : '—', '+는 추가납부, −는 환급 · ' + R.length + '명'],
     ['추가납부 / 환급 인원', up + '명 / ' + down + '명', '2월 급여에서 정산'],
     ['대표님·직원 확인 남음', (open.length - law) + '건', '대표님 확인사항 엑셀 기준'],
     ['법령 체크 결정 대기', law + '건', '기준·숫자는 결정 전까지 그대로']].forEach(function (k) {
      var t = el('div', 'tile'); t.append(el('span', 'lab', k[0]), el('span', 'num', k[1]), el('span', 'note', k[2]));
      $('tiles').append(t);
    });

    steps.forEach(function (s) {
      var c = stCls[s['상태']] || 'manual';
      var li = el('li', 'step st-' + c), top = el('div', 'top');
      top.append(el('span', 'name', s['단계']), el('span', 'chip c-' + c, s['상태']));
      li.append(top, el('span', 'who', '담당 ' + s['담당']), el('span', 'what', s['하는 일']), el('span', 'out', s['산출물']), el('span', 'memo', s['메모']));
      $('flow').append(li);
    });

    var rows = R.slice().sort(function (x, y) { return y['소득세 차감'] - x['소득세 차감']; });
    var ext = Math.max.apply(null, rows.map(function (r) { return Math.abs(r['소득세 차감']); }).concat([1]));
    rows.forEach(function (r) {
      var v = r['소득세 차감'], b = el('div', 'bar'), neg = el('div', 'neg'), pos = el('div', 'pos');
      var side = v < 0 ? neg : pos, f = el('div', 'fill'), w = Math.max(0.5, Math.abs(v) / ext * 78);
      f.style.width = w + '%'; side.append(f);
      var l = el('span', 'lbl', sgn(v));
      if (v < 0) l.style.right = (w + 2) + '%'; else l.style.left = (w + 2) + '%';
      side.append(l);
      b.title = r['성명'] + ' ' + sgn(v) + '원 (' + (v > 0 ? '추가납부' : v < 0 ? '환급' : '0') + ')';
      b.append(el('span', 'nm', r['성명']), neg, pos);
      $('bars').append(b);
    });
    R.forEach(function (r) {
      var tr = el('tr');
      tr.append(el('td', '', r['성명']), el('td', '', r['구분']), el('td', '', r['적용']), el('td', 'n', fmt(r['결정세액'])),
        el('td', 'n ' + cls(r['소득세 차감']), sgn(r['소득세 차감'])), el('td', 'n ' + cls(r['지방 차감']), sgn(r['지방 차감'])));
      $('rtable').append(tr);
    });

    var kinds = ['전체'].concat(Array.from(new Set(I.map(function (r) { return r['구분']; }))));
    function drawIssues() {
      var tb = $('itable'); tb.replaceChildren();
      I.filter(function (r) { return sel.kind === '전체' || r['구분'] === sel.kind; }).forEach(function (r) {
        var v = r['소득세 변화'], tr = el('tr'), st = el('td'), ch = el('span', 'chip ' + (isOpen(r) ? 'c-wait' : 'c-done'), r['상태']);
        st.append(ch);
        tr.append(el('td', '', r['번호']), el('td', '', r['구분']), el('td', '', r['대상']), el('td', '', r['항목']), el('td', '', r['묻는 곳']),
          (v == null ? el('td', '', r['바뀌는 것'] || '') : el('td', 'n ' + cls(v), sgn(v))), st);
        tb.append(tr);
      });
      document.querySelectorAll('#filter button').forEach(function (bt) { bt.setAttribute('aria-pressed', String(bt.dataset.k === sel.kind)); });
    }
    kinds.forEach(function (k) {
      var n = k === '전체' ? I.length : I.filter(function (r) { return r['구분'] === k; }).length;
      var bt = el('button', '', k + ' ' + n); bt.type = 'button'; bt.dataset.k = k;
      bt.addEventListener('click', function () { sel.kind = k; drawIssues(); });
      $('filter').append(bt);
    });
    drawIssues();
  }

  $('made').textContent = D.made;
  remember();
  render();
  // 60초마다 새로 읽기(주소의 #업체|연도는 그대로라 보던 화면이 유지된다)
  setTimeout(function () { location.reload(); }, 60000);
})();
</script>
</body>
</html>
"""


def free_path(p):
    if not os.path.exists(p):
        return p
    stem, ext = os.path.splitext(p)
    n = 2
    while os.path.exists(f'{stem}_{n}{ext}'):
        n += 1
    return f'{stem}_{n}{ext}'


out = OUT if a.replace else free_path(OUT)
page = PAGE.replace('__TITLE__', html.escape(TITLE)).replace('__SUB__', html.escape(SUB)).replace('__DATA__', payload)
with open(out, 'w', encoding='utf-8') as fh:
    fh.write(page)
print(out)
