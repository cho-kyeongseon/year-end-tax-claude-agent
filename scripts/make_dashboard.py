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
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700&family=Space+Grotesk:wght@500;700&display=swap">
<!-- 디자인과 틀은 중소기업·세액공제 판단기와 같음. 원본은 홈페이지/판단기틀, 고친 뒤 적용.py 실행 -->
<style id="sh-css">
/* 판단기 틀 — 중소기업·세액공제 판단기의 디자인. 원본: 홈페이지/판단기틀/판단기틀.css (고치면 적용.py로 각 도구에 다시 넣는다) */
:root{color-scheme:light dark;--bg:light-dark(#fff,#0f1626);--ink:light-dark(#252b38,#dde2ec);--sub:light-dark(#4a5268,#a9b2cc);--zone:light-dark(#eff5ff,#182338);--line:light-dark(#c6d7f3,#334666);--co:#3a73d9;--lk:light-dark(#2a60c4,#9dc0ff);--ok:light-dark(#0b6b3a,#6fdca0);--no:light-dark(#b8150f,#ff9a92);--wait:light-dark(#8a5200,#ffc56b);--field:light-dark(#fff,#0f1626);--trk:light-dark(#d3e3fd,#294063);--thead:light-dark(#1d3b78,#22447f)}
:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
*{box-sizing:border-box;min-width:0}
[hidden]{display:none!important}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.6 "Noto Sans KR",system-ui,sans-serif;overflow-x:clip;word-break:keep-all;overflow-wrap:anywhere}
h1,h2,h3,p{margin:0}h2{font-size:22px;line-height:1.3}h3{font-size:17px}
.w{max-width:1240px;margin:auto;padding-inline:max(16px,3vw)}
.num{font-family:"Space Grotesk","Noto Sans KR",sans-serif;font-variant-numeric:tabular-nums}
button,input,select,textarea{font:inherit;color:inherit}
button,a.btn{min-height:44px;padding:0 16px;border:1px solid var(--line);background:var(--field);border-radius:4px;cursor:pointer}
a.btn{display:inline-flex;align-items:center;color:inherit;text-decoration:none}
button.p,a.btn.p{background:var(--co);border-color:var(--co);color:#fff}
button:disabled{opacity:.55;cursor:default}
:focus-visible{outline:3px solid light-dark(#0b0f1c,#fff);outline-offset:2px}
input,select,textarea{width:100%;min-height:44px;padding:6px 10px;border:1px solid var(--line);border-radius:4px;background:var(--field)}
select option{background:light-dark(#fff,#0f1626);color:light-dark(#252b38,#dde2ec)}
input:disabled,select:disabled{color:var(--sub);background:var(--zone)}
input[type=checkbox],input[type=radio]{width:22px;min-height:22px;height:22px;flex:none;margin:2px 0 0;accent-color:var(--co)}
a{color:var(--lk)}small,.s{font-size:14px;color:var(--sub)}
.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:15px}td,th{padding:9px 10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}th{font-weight:500;color:var(--sub);font-size:14px}
td.num,th.num{text-align:right}
.Y{color:var(--ok)}.N{color:var(--no)}.W{color:var(--wait)}

/* 상단 파란 띠: 제목, 예시·저장·새로 작성·파일 열기, 큰 결과, 설명 */
#sh-head{background:var(--co);color:#fff}
#sh-head .w{padding-block:22px 26px}
.sh-top{display:flex;flex-wrap:wrap;gap:10px 16px;align-items:center;justify-content:space-between}
.sh-top h1{font-size:19px;font-weight:700;line-height:1.6;letter-spacing:0}.sh-top div{display:flex;flex-wrap:wrap;gap:8px}
#sh-head button,#sh-head select{background:transparent;border-color:#ffffff80;color:#fff;font-size:15px;width:auto}#sh-head option{color:#000;background:#fff}
#sh-head :focus-visible{outline-color:#fff}
#sh-vd{font-size:clamp(32px,6vw,52px);line-height:1.1;font-weight:700;margin-top:22px}
#sh-hm{margin-top:10px}#sh-hm:empty{display:none}#sh-hm button{margin-left:8px}
#sh-head #sh-keep{background:#fff;color:#2557b3;border-color:#fff;font-weight:700}
#sh-vs{max-width:68ch;margin-top:10px;min-height:3.2em}
/* 요건별 판정 띠 */
#sh-gates{position:sticky;top:0;z-index:5;background:var(--co);color:#fff;border-top:1px solid #ffffff40}
#sh-gates ol{display:grid;grid-auto-flow:column;grid-auto-columns:1fr;margin:0;padding:0;list-style:none}
#sh-gates .w{padding-inline:0}
#sh-gates li{padding:10px max(8px,1.4vw);border-right:1px solid #ffffff40;font-size:14px}#sh-gates li:last-child{border:0}
#sh-gates li.good,#sh-gates li.bad{border-right-color:#c3cce6;border-bottom:2px solid #3a73d9}
#sh-gates b{display:block;font-size:17px;line-height:1.3}
#sh-gates li.bad{background:#fff;color:#a8322c}#sh-gates li.good{background:#fff;color:#0b6b3a}#sh-gates li.warn{background:#fff;color:#8a5200;border-right-color:#c3cce6;border-bottom:2px solid #3a73d9}

/* 왼쪽 메뉴 */
.shell{display:grid;grid-template-columns:216px minmax(0,1fr);min-height:calc(100vh - 232px)}
.side{background:var(--zone);border-right:1px solid var(--line)}
.side table{font-size:15px}.side td,.side th{padding:0;border-bottom:1px solid var(--line)}.side th{padding:12px 16px}
.side a{display:block;padding:12px 16px;color:var(--ink);text-decoration:none;font-weight:700;line-height:1.4}
.side a span{display:block;margin-top:2px;font-size:14px;font-weight:400;color:var(--sub)}.side a span:empty{display:none}
.side a[aria-current]{background:var(--co);color:#fff}.side a[aria-current] span{color:#fff}
.side .grp th{padding:16px 16px 6px;font-weight:700}
.lawd{padding:16px;font-size:14px;line-height:1.5;color:var(--sub)}.lawd>*{display:block}.lawd b{color:var(--ink)}

/* 본문: 왼쪽 입력, 오른쪽 근거 */
.vw{padding-block:26px 40px}.vw>h2,.vw section>h2{margin-bottom:6px}.vw>section+section,.vw>.two+section{margin-top:34px}
.io{display:grid;grid-template-columns:minmax(0,1.15fr) minmax(0,1fr);gap:clamp(20px,3vw,44px);padding-block:28px}
section.f{padding-block:0 28px}section.f>h2{margin-bottom:4px}
.g{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:14px;margin-top:14px}
label.t{display:grid;gap:4px;font-size:15px;font-weight:500;align-content:start}label.t small{font-weight:400}
label.c{display:flex;gap:10px;margin-top:12px;font-size:15px;line-height:1.5}
.row{background:var(--zone);padding:14px;margin-top:12px;border-radius:4px}.row .g{margin-top:0}
.row .h{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:8px}.row .h button{font-size:14px}
.add{margin-top:12px}
.asd{align-self:start}
.asd>div{background:var(--zone);padding:18px;margin-bottom:14px;border-radius:4px}
.why{margin:10px 0 0;padding:0;list-style:none}.why li{padding:9px 0;border-top:1px solid var(--line);font-size:15px}.why b{margin-right:6px}
.bar{margin-top:14px;font-size:14px}.bar p{display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}
.trk{height:26px;background:var(--trk);position:relative;margin-top:4px}.trk i{display:block;height:100%;background:var(--co)}.trk i.o{background:light-dark(#e0645c,#e57a72)}.trk u{position:absolute;top:-4px;bottom:-4px;width:3px;background:var(--ink)}
.btns{display:flex;flex-wrap:wrap;gap:8px}.sh-msg{min-height:1.6em;margin-top:8px}
.kv{margin-top:14px}.kv th{width:11em;font-size:15px}.kv td{font-weight:500}.kv .big{font-size:22px;font-weight:700;line-height:1.3}
.ul{margin:8px 0 0;padding-left:20px;font-size:15px}.ul li{margin-bottom:8px}
.two{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:clamp(20px,3vw,40px);margin-top:34px}
.det{border-top:1px solid var(--line);padding:12px 0}.det summary{cursor:pointer;font-weight:700;min-height:32px}
/* 강조: 결과 줄은 연한 파랑 + 굵게, 해당 줄은 파랑 반전, 넓은 표 머리는 남색 */
tr.on td,tr.on th,tr.total td,tr.total th{background:var(--zone);font-weight:700;color:var(--ink)}tr.sub td,tr.sub th{font-size:14px;color:var(--sub)}tr.me td{background:var(--co);color:#fff}tr.off td{color:var(--sub)}
.asd tr.on td,.asd tr.on th,.asd tr.total td,.asd tr.total th{background:var(--trk)}
.dark thead th{background:var(--thead);color:#fff;font-size:15px}
.band{background:var(--zone);padding-block:32px}.band.b{background:var(--bg)}.band h2{margin-bottom:6px}
.law{columns:2 340px;gap:40px;padding-left:20px;font-size:15px;margin:14px 0 0}.law li{break-inside:avoid;margin-bottom:10px}
/* 예전 도구에서 쓰던 이름 */
:root{--mute:var(--sub);--soft:var(--zone);--acc:var(--no);--sky:var(--co)}
.hint{font-size:14px;color:var(--sub);margin-top:6px}.warn:empty{display:none}

/* 저장 목록 */
.lf{display:grid;grid-template-columns:2fr 1fr;gap:10px;margin:16px 0}
#sh-lt .btns button{padding:0 12px;font-size:14px}#sh-lt .num{white-space:nowrap}

@media(min-width:1131px){.asd{position:sticky;top:76px;max-height:calc(100vh - 92px);overflow-y:auto}}
@media(max-width:1130px){.io,.two{grid-template-columns:minmax(0,1fr)}}
@media(max-width:860px){.shell{grid-template-columns:150px minmax(0,1fr)}.side a,.side th,.side .grp th{padding-inline:10px}}
@media(max-width:600px){.shell{display:block}.side{border:0}.side thead{display:none}.side tbody{display:grid;grid-template-columns:1fr 1fr}.side tr{display:block}.side .grp{grid-column:1/-1}.side .grp th{display:block}.side td{display:block;height:100%}.side a{height:100%}
.kv th{width:7.5em}.lf{grid-template-columns:1fr}
.stack thead{display:none}.stack tr{display:grid;padding-block:10px;border-bottom:1px solid var(--line)}.stack td{display:flow-root;border:0;padding:3px 0;padding-inline-start:8em;text-align:left!important}.stack td::before{content:attr(data-l);float:inline-start;width:7.5em;margin-inline-start:-8em;color:var(--sub);font-size:14px}}
@media(prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}}
@media print{:root{color-scheme:light}.side,.sh-top div,#sh-hm,#sh-gates,[data-keep],.noprint{display:none!important}.shell{display:block}#sh-head{background:#fff;color:#000}#sh-vs{min-height:0}.io{display:block}.asd{max-height:none;position:static}tr{break-inside:avoid}}
</style>
<style>
:root{--muted:var(--sub);--bad:var(--no);--warnc:var(--wait)}
#cursub{font-size:14px;margin-top:6px}#cursub:empty{display:none}#sh-gates small{color:inherit;display:block;font-size:14px}
.flow{list-style:none;margin:14px 0 0;padding:0;display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:12px}
.step{background:var(--zone);border-radius:4px;padding:14px;display:flex;flex-direction:column;gap:4px;font-size:15px}
.step .top{display:flex;justify-content:space-between;gap:8px;align-items:baseline}.step .name{font-weight:700;font-size:17px}.step .who,.step .out{font-size:14px;color:var(--sub)}
.chip{font-size:14px;font-weight:700;white-space:nowrap}.c-done{color:var(--ok)}.c-wait{color:var(--wait)}.c-manual{color:var(--sub)}
.bars{display:flex;flex-direction:column;gap:6px;overflow-x:auto}.two{margin-top:14px;align-items:start}
.bars .bar{display:grid;grid-template-columns:60px 1fr 1fr;align-items:center;margin:0}.bar .nm{color:var(--sub)}.bar .neg,.bar .pos{height:26px;position:relative}.bar .neg{border-right:1px solid var(--sub)}
.bar .fill{position:absolute;top:3px;bottom:3px}.bar .neg .fill{right:0;background:var(--co)}.bar .pos .fill{left:0;background:light-dark(#e0645c,#e57a72)}
.bar .lbl{position:absolute;top:50%;transform:translateY(-50%);white-space:nowrap;font-variant-numeric:tabular-nums}
td.n,th.n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}.up{color:var(--no)}.down{color:var(--lk)}.zero{color:var(--sub)}
.filter{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0}.filter button{font-size:15px}.filter button[aria-pressed=true]{background:var(--co);border-color:var(--co);color:#fff;font-weight:700}
.foot{font-size:14px;color:var(--sub)}
/* 실행 화면 안에 들어갔을 때: 메뉴는 바깥 것을 쓰고 모든 구획을 이어서 보여 준다 */
.in .side,.in #sh-head h1{display:none}.in .shell{display:block}.in #sh-head .w{padding-block:14px 18px}.in #sh-vd{display:none}.in #sh-vs{min-height:0}
@media print{.vw[hidden]{display:block!important}}
</style>
</head>
<body>
<header id="sh-head"><div class="w">
<div class="sh-top"><h1>__TITLE__</h1><div>
<select id="pick-company" aria-label="업체 고르기"></select><select id="pick-year" aria-label="귀속연도 고르기"></select>
<button type="button" id="reload">새로고침</button><button type="button" id="print">인쇄</button></div></div>
<p id="sh-vd"><span id="cur"></span></p><p id="sh-vs"><span id="take"></span></p><p id="cursub"></p>
</div></header>
<div class="shell"><nav class="side" aria-label="메뉴"><table><thead><tr><th>메뉴</th></tr></thead><tbody>
<tr><td><a href="#flow">작업 흐름<span id="s-flow"></span></a></td></tr>
<tr><td><a href="#people">직원별 정산 결과<span id="s-people"></span></a></td></tr>
<tr><td><a href="#issues">남은 확인 사항<span id="s-issues"></span></a></td></tr>
</tbody></table><p class="lawd"><b>만든 시각</b><span id="made"></span><span>열어 두면 60초마다 새로 읽습니다.</span></p></nav>
<div id="app">
<div id="sh-gates"><div class="w"><ol id="tiles"></ol></div></div>
<div id="v-flow" class="w vw"><h2>작업 흐름</h2>
<p class="s">/연말정산을 실행하면 이 순서로 진행됩니다. ‘대기’와 ‘진행 중’은 사용자 차례, ‘수동 처리’는 팀 단계 대신 직접 처리한 것입니다.</p>
<ol class="flow" id="flow"></ol></div>
<div id="v-people" class="w vw"><h2>직원별 정산 결과</h2>
<p class="s">소득세 차감징수세액입니다. 오른쪽(빨강)은 추가납부, 왼쪽(파랑)은 환급입니다.</p>
<div class="two"><div class="bars" id="bars" role="img" aria-label="직원별 소득세 차감징수세액 막대그래프"></div>
<div class="scroll"><table><thead><tr><th>성명</th><th>구분</th><th>적용</th><th class="n">결정세액</th><th class="n">소득세 차감</th><th class="n">지방 차감</th></tr></thead><tbody id="rtable"></tbody></table></div></div></div>
<div id="v-issues" class="w vw"><h2>남은 확인 사항</h2>
<p class="s">대표님 확인사항 엑셀(가장 최근 파일)과 법령 체크 엑셀에서 읽습니다. 엑셀의 확인 칸을 ‘확인됨’이나 ‘해당없음’으로, 법령 체크의 결정·처리 칸을 바꾸면 여기서도 끝난 것으로 표시됩니다. 금액의 +는 더 내는 것, −는 덜 내는 것입니다.</p>
<div class="filter" id="filter"></div>
<div class="scroll"><table><thead><tr><th>번호</th><th>구분</th><th>대상</th><th>항목</th><th>묻는 곳</th><th>답에 따라 바뀌는 것</th><th>상태</th></tr></thead><tbody id="itable"></tbody></table></div></div>
<p class="foot w" style="padding-bottom:32px">팀작업결과물(계산결과, 대표님 확인사항, 법령 체크, 진행상태)을 읽어 만든 화면입니다. 엑셀에 답을 적은 뒤에는 ‘대시보드 갱신’이라고 말하면 다시 만듭니다. 직원 이름과 금액이 들어 있어 GitHub에는 올리지 않습니다.</p>
</div></div>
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
    var opt = function (v, t) { var e = el('option', '', t); e.value = v; return e; };
    $('pick-company').replaceChildren.apply($('pick-company'), companies.map(function (c) { return opt(c, c + ' · ' + yearsOf(c)[0] + ' ' + nowStep(find(c, yearsOf(c)[0]))); }));
    $('pick-year').replaceChildren.apply($('pick-year'), (sel.c ? yearsOf(sel.c) : []).map(function (y) { return opt(y, y + '년 · ' + find(sel.c, y)['날짜'] + ' 최종'); }));
    $('pick-company').value = sel.c || ''; $('pick-year').value = sel.y || '';
  }
  $('pick-company').onchange = function () { choose(this.value); };
  $('pick-year').onchange = function () { choose(sel.c, this.value); };
  $('reload').onclick = function () { location.reload(); };
  $('print').onclick = function () { print(); };

  // 왼쪽 메뉴. 주소의 #는 업체|연도에 쓰므로 고른 메뉴는 따로 기억한다
  var inside = window !== window.top, links = Array.from(document.querySelectorAll('.side a'));
  if (inside) document.documentElement.className = 'in';
  function view(v) {
    links.forEach(function (a) { var k = a.getAttribute('href').slice(1); $('v-' + k).hidden = !inside && k !== v; if (k === v) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
    try { sessionStorage.setItem('ys-view', v); } catch (e) { /* 기억 못 해도 화면은 그대로 */ }
  }
  links.forEach(function (a) { a.onclick = function (e) { e.preventDefault(); view(a.getAttribute('href').slice(1)); scrollTo(0, 0); }; });
  var v0 = null; try { v0 = sessionStorage.getItem('ys-view'); } catch (e) { v0 = null; }
  view(['flow', 'people', 'issues'].indexOf(v0) >= 0 ? v0 : 'flow');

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
      var t = el('li', '', k[0]); t.append(el('b', '', k[1]), el('small', '', k[2]));
      $('tiles').append(t);
    });

    steps.forEach(function (s) {
      var c = stCls[s['상태']] || 'manual';
      var li = el('li', 'step st-' + c), top = el('div', 'top');
      top.append(el('span', 'name', s['단계']), el('span', 'chip c-' + c, s['상태']));
      li.append(top, el('span', 'who', '담당 ' + s['담당']), el('span', 'what', s['하는 일']), el('span', 'out', s['산출물']), el('span', 'memo', s['메모']));
      $('flow').append(li);
    });

    $('s-flow').textContent = done + ' / ' + steps.length + '단계 끝남'; $('s-people').textContent = R.length + '명'; $('s-issues').textContent = open.length + '건 남음';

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
