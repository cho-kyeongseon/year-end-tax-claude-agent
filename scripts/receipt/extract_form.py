# -*- coding: utf-8 -*-
"""정답 서식 PDF에서 빈 서식(괘선·제목·칸 번호)만 꺼내 template.html 을 만든다.

- 한 번만 돌리면 되는 개발용 도구다. 생성기(make_receipts.py)는 template.html 만 읽는다.
- 값(파란 글씨, Malgun Gothic 'mg' 글꼴), 선택 동그라미, '실습용 가상자료' 워터마크('wm' 글꼴),
  노란 강조 사각형은 빼고 괘선·검은 글자·회색 바탕만 옮긴다.
- 서식 개정 시: 새 서식 PDF 를 --src 로 주고 다시 돌린다.

실행: python scripts/receipt/extract_form.py --src <서식 PDF> [--out scripts/receipt/template.html]
"""
import argparse
import html
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from pdfgeom import PDF  # noqa: E402

# 한컴 글꼴의 두 자리 원문자(⑯-1, ⑱, ⑦① 등)는 유니코드가 없는 글리프 두 개(십의 자리+일의 자리)로 찍혀 있다.
# 글리프 번호 -> 숫자 (정답 서식 PDF 를 보고 맞춘 표)
PUA_DIGITS = {
    '/F4': {3: '1x', 4: '6', 5: '8', 6: '9', 7: '2x', 8: '0'},
    '/F6': {3: '7x', 4: '7', 5: '8', 6: '9', 8: '2', 9: '3', 10: '4', 11: '5', 12: '2x', 13: '1',
            14: '1x', 15: '6', 16: '4x', 17: '5x', 18: '0', 19: '3x', 20: '6x', 21: '8x', 7: 'O'},
}

FONT_CSS = {
    '/F1': 'f1',   # 돋움체
    '/T2': 't2',   # 제목(한컴 글꼴) -> 굵은 고딕
    '/T3': 't3',
    '/F4': 'f6',   # 바탕
    '/F6': 'f6',
}


def col(c):
    return '#%02x%02x%02x' % tuple(int(round(v * 255)) for v in c)


def build_page(pdf, pno):
    texts, segs, rects, curves = pdf.page_items(pno)
    items = []
    seen = {}
    for t in texts:
        if t['font'] in ('/mg', '/wm'):
            continue
        key = (t['font'], round(t['x'], 1), round(t['y'], 1), t['text'], tuple(t['codes']))
        if key in seen and t['font'] not in PUA_DIGITS:  # 같은 자리에 두 번 찍은 글자(굵게 보이려는 것)는 한 번만
            seen[key]['tr'] = max(seen[key]['tr'], t['tr'] or 2)
            continue
        seen[key] = t
        items.append((t['seq'], 't', t))
    for s in segs:
        if s[5] == (0, 0, 0.45):
            continue
        items.append((s[7], 's', s))
    for r in rects:
        if r[4] == (1.0, 1.0, 0.8157):
            continue
        items.append((r[5], 'r', r))
    items.sort(key=lambda z: z[0])
    out = []
    pend = None  # 두 자리 원문자 앞 글리프
    for _, kind, it in items:
        if kind == 's':
            x1, y1, x2, y2, w, c, dash, _ = it
            da = ' stroke-dasharray="%s"' % ' '.join('%.2f' % v for v in dash) if dash else ''
            out.append('<line x1="%.2f" y1="%.2f" x2="%.2f" y2="%.2f" stroke="%s" stroke-width="%.2f"%s/>' % (x1, y1, x2, y2, col(c), w, da))
        elif kind == 'r':
            x0, y0, x1, y1, c, _ = it
            out.append('<rect x="%.2f" y="%.2f" width="%.2f" height="%.2f" fill="%s"/>' % (x0, y0, x1 - x0, y1 - y0, col(c)))
        else:
            t = it
            f = t['font']
            if f in PUA_DIGITS and t['codes'] and all(c in PUA_DIGITS[f] for c in t['codes']) and any(ch in '￿' or ch == '◯' for ch in t['text']):
                dg = ''.join(PUA_DIGITS[f][c] for c in t['codes'])
                if dg == 'O':
                    out.append(circ(t['x'], t['y'], t['size'], ''))
                    pend = None
                    continue
                if dg.endswith('x'):
                    pend = (t['x'], t['y'], t['size'], dg[0])
                    continue
                if pend and abs(pend[0] - t['x']) < 0.5 and abs(pend[1] - t['y']) < 0.5:
                    out.append(circ(t['x'], t['y'], t['size'], pend[3] + dg))
                    pend = None
                    continue
            s = t['text']
            if not s.strip():
                continue
            if '?' in s or '' in s:
                print('경고: 글자 변환 실패', pno + 1, t['x'], t['y'], repr(s), t['codes'], file=sys.stderr)
            cls = FONT_CSS.get(f, 'f1')
            extra = ''
            n = len(s.rstrip())
            if n > 1 and t['w'] > 0:
                # 끝 공백 폭은 빼고 길이를 맞춘다
                trail = len(s) - n
                per = t['w'] / max(len(s), 1)
                ln = t['w'] - trail * per if trail else t['w']
                extra = ' textLength="%.2f" lengthAdjust="spacingAndGlyphs"' % ln
            if t['tr'] == 2:
                cls += ' b'
            fill = '' if t['color'] == (0, 0, 0) else ' fill="%s"' % col(t['color'])
            out.append('<text class="%s" x="%.2f" y="%.2f" font-size="%.2f"%s%s>%s</text>' % (
                cls, t['x'], t['y'], t['size'], extra, fill, html.escape(s.rstrip())))
    return '\n'.join(out)


def circ(x, y, size, num):
    cx = x + size * 0.5
    cy = y - size * 0.36
    r = size * 0.43
    s = '<circle cx="%.2f" cy="%.2f" r="%.2f" fill="none" stroke="#000" stroke-width="%.2f"/>' % (cx, cy, r, size * 0.05)
    if num:
        fs = size * (0.55 if len(num) > 1 else 0.7)
        s += '<text class="f1 cn" x="%.2f" y="%.2f" font-size="%.2f" text-anchor="middle" textLength="%.2f" lengthAdjust="spacingAndGlyphs">%s</text>' % (
            cx, cy + fs * 0.36, fs, r * 1.25, num)
    return s


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', required=True)
    ap.add_argument('--out', default=os.path.join(HERE, 'template.html'))
    a = ap.parse_args()
    pdf = PDF(a.src)
    pages = []
    for pno in range(3):
        body = build_page(pdf, pno)
        pages.append(
            '<section class="page" data-page="%d">\n<svg class="form" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 595 841">\n'
            '<g class="grid">\n%s\n</g>\n<g class="values">\n<!--VALUES_P%d-->\n</g>\n</svg>\n</section>' % (pno + 1, body, pno + 1))
    doc = ('<!DOCTYPE html>\n<html lang="ko">\n<head>\n<meta charset="utf-8">\n<title>근로소득 원천징수영수증</title>\n'
           '<!-- 이 파일은 extract_form.py 가 정답 서식 PDF 의 괘선·글자를 옮겨 만든 것. 값은 make_receipts.py 가 VALUES 자리에 넣는다. -->\n'
           '<link rel="stylesheet" href="receipt.css">\n<!--INLINE_CSS-->\n</head>\n<body>\n%s\n</body>\n</html>\n') % '\n'.join(pages)
    open(a.out, 'w', encoding='utf-8').write(doc)
    print('wrote', a.out, len(doc))


if __name__ == '__main__':
    main()
