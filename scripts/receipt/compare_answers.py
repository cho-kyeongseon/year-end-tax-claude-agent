# -*- coding: utf-8 -*-
"""정답 영수증 PDF 의 값을 칸 키(fields.py)로 옮겨 정답값.json 을 만들고, 생성기 입력값과 칸 단위로 비교한다.

실행:
  python scripts/receipt/compare_answers.py --answers <정답 PDF 폴더> --data <영수증입력.json> --company <회사 json>
      --expected-out <정답값.json> --report <정답대조.md> [--causes <불일치원인.json>] [--only 정유진]

- 정답 PDF 의 파란 값(Malgun Gothic 글자)·동그라미·V 표시를 위치로 칸 키에 맞춘다(fields.py 의 칸 사각형).
- 우리 값은 make_receipts.py 가 찍는 글자 그대로(fmt) 만들어 비교한다.
- --causes: {"성명": {"칸 키": ["B 계산"|"서식·변환", "원인 설명"]}} — 불일치 원인 메모.
"""
import argparse
import glob
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fields as F  # noqa: E402
from make_receipts import fmt, lookup, normalize  # noqa: E402
from pdfgeom import PDF  # noqa: E402
from ttfmetrics import text_width  # noqa: E402


def extract(pdf_path):
    p = PDF(pdf_path)
    exp, unmatched = {}, []
    for pno in range(3):
        texts, segs, rects, curves = p.page_items(pno)
        page = pno + 1
        for t in texts:
            if t['font'] != '/mg':
                continue
            s = t['text']
            cx = t['x'] + text_width(s, t['size']) / 2
            cy = t['y'] - 0.35 * t['size']
            if page == 1 and s == 'V':
                best = min(((abs(pos[0] - t['x']) + abs(pos[1] - t['y']), k, v) for k, opts in F.CHECKS.items() for v, pos in opts.items()))
                if best[0] < 3:
                    exp[best[1]] = best[2]
                    continue
            cand = [sl for sl in F.SLOTS if sl['page'] == page and sl['match']
                    and sl['match'][0] - 0.5 <= cx <= sl['match'][2] + 0.5 and sl['match'][1] - 0.5 <= cy <= sl['match'][3] + 0.5]
            if not cand:
                unmatched.append({'page': page, 'x': t['x'], 'y': t['y'], 'text': s})
                continue
            # 정답 대조용 범위를 따로 준 칸 > 작은 칸 순
            sl = min(cand, key=lambda z: (z['match'] == z['rect'], (z['match'][2] - z['match'][0]) * (z['match'][3] - z['match'][1])))
            if sl['key'] in exp:
                exp[sl['key']] += ' ' + s
            else:
                exp[sl['key']] = s
        if page == 1:
            for c in curves:
                cx, cy = (c[0] + c[2]) / 2, (c[1] + c[3]) / 2
                best = min(((abs(pos[0] - cx) + abs(pos[1] - cy), ch['key'], v) for ch in F.CHOICES for v, pos in ch['options'].items()))
                if best[0] < 3:
                    exp[best[1]] = str(best[2])
                else:
                    unmatched.append({'page': 1, 'x': cx, 'y': cy, 'text': '(동그라미)'})
    return exp, unmatched


def ours(rec):
    out = {}
    for sl in F.SLOTS:
        v = lookup(rec, sl['key'])
        if sl['kind'] == 'check':
            if v:
                out[sl['key']] = str(v)
            continue
        s = fmt(v, sl['kind'])
        if s is not None:
            out[sl['key']] = s
    for c in F.CHOICES:
        v = lookup(rec, c['key'])
        if v not in (None, ''):
            out[c['key']] = str(v)
    return out


def desc_of(key):
    for sl in F.SLOTS:
        if sl['key'] == key:
            return ('%s %s' % (sl['num'], sl['desc'])).strip().replace('|', '/'), sl['page']
    for c in F.CHOICES:
        if c['key'] == key:
            return ('%s %s' % (c['num'], c['desc'])).strip().replace('|', '/'), 1
    return key, 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--answers', required=True)
    ap.add_argument('--data', required=True)
    ap.add_argument('--company', required=True)
    ap.add_argument('--expected-out', required=True)
    ap.add_argument('--report', required=True)
    ap.add_argument('--causes')
    ap.add_argument('--only', default='')
    a = ap.parse_args()
    data = json.load(open(a.data, encoding='utf-8'))
    company = json.load(open(a.company, encoding='utf-8'))
    causes = json.load(open(a.causes, encoding='utf-8')) if a.causes and os.path.exists(a.causes) else {}
    only = [x for x in a.only.split(',') if x]
    recs = {e['emp']['name']: normalize(e, company) for e in data['employees']}
    names = only or list(recs)

    expected = {}
    lines = ['# 원천징수영수증 정답 대조', '',
             '- 정답: `_work/정답영수증/<성명>_정답.pdf` 의 1~3쪽 파란 값·동그라미·V 표시를 위치로 칸 키에 옮긴 `_work/정답값.json`',
             '- 우리 값: `06_원천징수영수증/입력/영수증입력.json`(build_input.py 출력)을 생성기가 찍는 글자 그대로 만든 것',
             '- 칸 단위 비교: 정답이나 우리 쪽 어느 한쪽에라도 값이 있는 칸만 센다(둘 다 빈칸이면 세지 않음).',
             '- 만든 도구: `scripts/receipt/compare_answers.py`', '']
    summary = []
    detail = []
    for name in names:
        pdfs = glob.glob(os.path.join(a.answers, '%s_*.pdf' % name))
        if not pdfs:
            continue
        exp, um = extract(pdfs[0])
        expected[name] = {'values': dict(sorted(exp.items())), 'unmatched': um}
        our = ours(recs[name])
        keys = sorted(set(exp) | set(our), key=lambda k: (desc_of(k)[1], k))
        ok = [k for k in keys if exp.get(k) == our.get(k)]
        bad = [k for k in keys if exp.get(k) != our.get(k)]
        cz = causes.get(name, {})
        nb = sum(1 for k in bad if cz.get(k, [''])[0] == 'B 계산')
        summary.append('| %s | %d | %d | %d | %d |' % (name, len(ok), len(bad), nb, len(bad) - nb))
        detail.append('## %s' % name)
        detail.append('')
        detail.append('일치 %d칸 / 불일치 %d칸 (정답 PDF 값 %d개, 위치를 칸에 못 맞춘 값 %d개)' % (len(ok), len(bad), len(exp), len(um)))
        detail.append('')
        if bad:
            detail.append('| 쪽 | 칸 | 키 | 정답 | 우리 값 | 구분 | 원인 |')
            detail.append('|---|---|---|---|---|---|---|')
            for k in bad:
                d, pg = desc_of(k)
                c = cz.get(k, ['미분류', ''])
                detail.append('| %s | %s | `%s` | %s | %s | %s | %s |' % (pg, d, k, exp.get(k, '(빈칸)'), our.get(k, '(빈칸)'), c[0], c[1]))
            detail.append('')
        if um:
            detail.append('칸에 못 맞춘 정답 값: ' + ', '.join('%d쪽 (%.0f,%.0f) %s' % (u['page'], u['x'], u['y'], u['text']) for u in um))
            detail.append('')
        detail.append('<details><summary>일치한 칸 %d개</summary>' % len(ok))
        detail.append('')
        detail.append('| 쪽 | 칸 | 키 | 값 |')
        detail.append('|---|---|---|---|')
        for k in ok:
            d, pg = desc_of(k)
            detail.append('| %s | %s | `%s` | %s |' % (pg, d, k, exp[k]))
        detail.append('')
        detail.append('</details>')
        detail.append('')
    lines += ['## 요약', '', '| 직원 | 일치 칸 | 불일치 칸 | 그중 B 계산 원인 | 그중 서식·변환 원인 |', '|---|---|---|---|---|'] + summary + [''] + detail
    extra = causes.get('_본문')
    if extra:
        lines += extra
    json.dump(expected, open(a.expected_out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    open(a.report, 'w', encoding='utf-8').write('\n'.join(lines) + '\n')
    sys.stdout.buffer.write(('\n'.join(summary) + '\n').encode('utf-8'))


if __name__ == '__main__':
    main()
