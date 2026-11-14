# -*- coding: utf-8 -*-
"""근로소득 원천징수영수증([별지 제24호서식(1)] 1~3쪽) PDF 생성기.

실행:
  python scripts/receipt/make_receipts.py --data <직원별 영수증 값 json> --company <회사 json> --out <출력 폴더>
선택:
  --only 이름1,이름2   일부 직원만
  --keep-html         PDF 옆에 html 도 남긴다(점검용)
  --edge <경로>        Edge 실행 파일(기본: C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe)

입력 json 형식은 schema.md. 표준 라이브러리만 쓰고, PDF 는 Edge 헤드리스 인쇄로 만든다.
"""
import argparse
import html
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fields as F  # noqa: E402
from ttfmetrics import text_width  # noqa: E402

EDGE = r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
VALUE_FONT = 'malgun.ttf'


# ------------------------------------------------------------ 값 꺼내기·형식
def lookup(rec, key):
    cur = rec
    for part in key.split('.'):
        if isinstance(cur, dict):
            cur = cur.get(part)
        elif isinstance(cur, list) and part.isdigit():
            i = int(part)
            cur = cur[i] if i < len(cur) else None
        else:
            return None
        if cur is None:
            return None
    return cur


def fmt(val, kind):
    if val is None or val == '' or val is False:
        return None
    if kind == 'num':
        if isinstance(val, str):
            return val
        v = int(round(val))
        return '{:,}'.format(v)
    if kind == 'rate':
        if isinstance(val, str):
            return val
        return '%.1f' % val
    if kind == 'date':
        m = re.match(r'(\d{4})[-.](\d{1,2})[-.](\d{1,2})', str(val))
        return '%s.%02d.%02d' % (m.group(1), int(m.group(2)), int(m.group(3))) if m else str(val)
    if kind == 'mark':
        return '○' if val is True else str(val)
    return str(val)


def normalize(rec, company):
    """회사 정보 합치기, 파생 칸(지급일 년·월·일, 징수의무자, 주민번호 앞·뒤) 채우기"""
    r = json.loads(json.dumps(rec))  # 깊은 복사
    comp = dict(company or {})
    comp.update(r.get('company') or {})
    r['company'] = comp
    pd = r.get('pay_date')
    if isinstance(pd, str):
        m = re.match(r'(\d{4})[-.](\d{1,2})[-.](\d{1,2})', pd)
        if m:
            r['pay_date'] = {'year': m.group(1), 'month': '%02d' % int(m.group(2)), 'day': '%02d' % int(m.group(3))}
    if not r.get('signer') and comp.get('name'):
        r['signer'] = ('%s %s' % (comp.get('name', ''), comp.get('ceo', ''))).strip()
    for p in (r.get('n76') or {}).get('persons') or []:
        rrn = p.get('rrn')
        if rrn and '-' in rrn and not p.get('rrn_front'):
            p['rrn_front'], p['rrn_back'] = rrn.split('-', 1)
    if r.get('n71_p2') is None and isinstance(r.get('n71'), dict):
        r['n71_p2'] = r['n71'].get('income')
    # 주(현) 근무처명·사업자번호는 비어 있으면 회사 정보로
    for key, ck in (('n09', 'name'), ('n10', 'bizno')):
        r.setdefault(key, {})
        if isinstance(r[key], dict) and not r[key].get('cur') and comp.get(ck):
            r[key]['cur'] = comp[ck]
    return r


# ------------------------------------------------------------ 그리기
def _text(x, y, size, s, anchor, cls='v'):
    a = {'l': 'start', 'r': 'end', 'c': 'middle'}[anchor]
    return '<text class="%s" x="%.2f" y="%.2f" font-size="%.2f" text-anchor="%s">%s</text>' % (cls, x, y, size, a, html.escape(s))


def draw_slot(slot, s):
    size = slot['size'] or 7.0
    pad = slot['pad'] if slot['pad'] is not None else 1.5
    x0, y0, x1, y1 = slot['rect']
    al = slot['align']
    if slot['x'] is not None:
        x = slot['x']
        if al == 'r':
            avail = x - x0 - 0.5
        elif al == 'l':
            avail = x1 - x - 0.5
        else:
            avail = 2 * min(x - x0, x1 - x) - 1.0
    else:
        x = {'r': x1 - pad, 'l': x0 + pad, 'c': (x0 + x1) / 2}[al]
        avail = (x1 - x0) - 2 * pad
    if slot['fit']:
        w = text_width(s, size, VALUE_FONT)
        if w > avail > 0:
            size = max(3.0, size * avail / w)
    y = slot['y'] if slot['y'] is not None else (y0 + y1) / 2 + 0.35 * size
    return _text(x, y, size, s, al)


def render_values(rec, page, person_offset=0, first_copy=True, warn=None):
    out = []
    for slot in F.SLOTS:
        if slot['page'] != page:
            continue
        key = slot['key']
        if slot['kind'] == 'check':
            val = lookup(rec, key)
            pos = F.CHECKS[key].get(val)
            if pos:
                out.append('<text class="v vb" x="%.2f" y="%.2f" font-size="%.2f">V</text>' % pos)
            continue
        if page == 3:
            m = re.match(r'n76\.persons\.(\d+)\.(.*)$', key)
            if m:
                key = 'n76.persons.%d.%s' % (int(m.group(1)) + person_offset, m.group(2))
            elif not first_copy:
                continue
        s = fmt(lookup(rec, key), slot['kind'])
        if s is None:
            continue
        out.append(draw_slot(slot, s))
    if page == 1:
        for c in F.CHOICES:
            val = lookup(rec, c['key'])
            if val is None or val == '':
                continue
            try:
                pos = c['options'][int(val)]
            except (KeyError, ValueError):
                if warn is not None:
                    warn.append('%s: 선택지에 없는 값 %r' % (c['key'], val))
                continue
            out.append('<ellipse class="vc" cx="%.2f" cy="%.2f" rx="%.2f" ry="%.2f"/>' % (pos[0], pos[1], c['r'][0], c['r'][1]))
    return '\n'.join(out)


def build_html(rec, template, css, warn):
    head, rest = template.split('<section class="page" data-page="1">', 1)
    sections = re.findall(r'<section class="page" data-page="\d+">.*?</section>', '<section class="page" data-page="1">' + rest, re.S)
    tail = rest[rest.rfind('</section>') + len('</section>'):]
    persons = ((rec.get('n76') or {}).get('persons')) or []
    copies = max(1, (len(persons) + F.PERSONS_PER_PAGE - 1) // F.PERSONS_PER_PAGE)
    for k, p in enumerate(persons):
        if p.get('card') and (k % F.PERSONS_PER_PAGE) >= F.CARD_PERSONS_PER_PAGE:
            if any(v for src in p['card'].values() for v in (src or {}).values()):
                warn.append('%s: %d번째 사람의 신용카드 등 사용액은 3쪽 아래 표(쪽마다 2명)에 칸이 없어 생략' % (rec.get('emp', {}).get('name'), k + 1))
    pages = []
    for sec in sections:
        pno = int(re.search(r'data-page="(\d+)"', sec).group(1))
        if pno != 3:
            pages.append(sec.replace('<!--VALUES_P%d-->' % pno, render_values(rec, pno, warn=warn)))
        else:
            for c in range(copies):
                vals = render_values(rec, 3, person_offset=c * F.PERSONS_PER_PAGE, first_copy=(c == 0), warn=warn)
                pages.append(sec.replace('<!--VALUES_P3-->', vals))
    head = head.replace('<link rel="stylesheet" href="receipt.css">', '').replace('<!--INLINE_CSS-->', '<style>\n%s\n</style>' % css)
    return head + '\n'.join(pages) + tail


# ------------------------------------------------------------ PDF
def print_pdf(edge, html_path, pdf_path):
    uri = Path(html_path).resolve().as_uri()
    last = ''
    for mode in ('--headless', '--headless=new'):
        if os.path.exists(pdf_path):
            os.remove(pdf_path)
        with tempfile.TemporaryDirectory() as prof:
            cmd = [edge, mode, '--disable-gpu', '--no-pdf-header-footer', '--no-first-run',
                   '--user-data-dir=%s' % prof, '--print-to-pdf=%s' % pdf_path, uri]
            try:
                p = subprocess.run(cmd, capture_output=True, timeout=180)
                last = (p.stderr or b'').decode('utf-8', 'replace')[-300:]
            except subprocess.TimeoutExpired:
                last = 'timeout'
        if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 1000:
            return True
    raise RuntimeError('Edge PDF 출력 실패: %s\n%s' % (pdf_path, last))


def main(argv=None):
    ap = argparse.ArgumentParser(description='근로소득 원천징수영수증 PDF 생성기')
    ap.add_argument('--data', required=True, help='직원별 영수증 값 json (schema.md)')
    ap.add_argument('--company', required=True, help='회사(원천징수의무자) 정보 json')
    ap.add_argument('--out', required=True, help='PDF 출력 폴더')
    ap.add_argument('--template', default=os.path.join(HERE, 'template.html'))
    ap.add_argument('--css', default=os.path.join(HERE, 'receipt.css'))
    ap.add_argument('--edge', default=os.environ.get('EDGE_PATH', EDGE))
    ap.add_argument('--only', default='', help='쉼표로 구분한 성명')
    ap.add_argument('--keep-html', action='store_true')
    a = ap.parse_args(argv)

    data = json.load(open(os.path.abspath(a.data), encoding='utf-8'))
    company = json.load(open(os.path.abspath(a.company), encoding='utf-8'))
    emps = data['employees'] if isinstance(data, dict) else data
    template = open(a.template, encoding='utf-8').read()
    css = open(a.css, encoding='utf-8').read()
    out = os.path.abspath(a.out)
    os.makedirs(out, exist_ok=True)
    only = set(x.strip() for x in a.only.split(',') if x.strip())

    done, warns = [], []
    for raw in emps:
        rec = normalize(raw, company)
        name = (rec.get('emp') or {}).get('name') or 'noname'
        if only and name not in only:
            continue
        w = []
        doc = build_html(rec, template, css, w)
        warns += w
        pdf = os.path.join(out, '%s_근로소득원천징수영수증.pdf' % name)
        if a.keep_html:
            hp = os.path.join(out, '%s_근로소득원천징수영수증.html' % name)
            open(hp, 'w', encoding='utf-8').write(doc)
            print_pdf(a.edge, hp, pdf)
        else:
            with tempfile.TemporaryDirectory() as td:
                hp = os.path.join(td, 'receipt.html')
                open(hp, 'w', encoding='utf-8').write(doc)
                print_pdf(a.edge, hp, pdf)
        done.append(pdf)
    log = ['만든 파일 %d개' % len(done)] + done + (['경고:'] + warns if warns else [])
    sys.stdout.buffer.write(('\n'.join(log) + '\n').encode('utf-8'))
    return done


if __name__ == '__main__':
    main()
