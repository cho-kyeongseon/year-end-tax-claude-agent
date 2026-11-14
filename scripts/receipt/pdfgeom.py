# -*- coding: utf-8 -*-
"""표준 라이브러리만으로 PDF(텍스트·괘선)를 읽는 작은 도구.

- 정답 영수증(MuPDF로 저장된 원천징수영수증)에서
  ① 글자 조각(위치·크기·색) ② 괘선(선분·채움 사각형)을 꺼낸다.
- 용도: template.html 의 괘선·제목을 정답 서식과 같게 만들 때(extract_form.py),
  정답값.json 을 만들 때(정답 대조) 쓴다. 생성기 실행에는 필요 없다.
좌표: pt 단위, 쪽 왼쪽 위가 (0,0), 아래로 갈수록 y 증가.
"""
import re
import zlib


def _num(t):
    return float(t)


class PDF:
    def __init__(self, path):
        self.data = open(path, 'rb').read()
        self.objs = {}
        for m in re.finditer(rb'(\d+) 0 obj\s*(.*?)endobj', self.data, re.S):
            self.objs[int(m.group(1))] = m.group(2)
        self._fonts = {}

    def stream(self, n):
        v = self.objs[n]
        i = v.find(b'stream')
        s = v[i + 6:]
        if s.startswith(b'\r\n'):
            s = s[2:]
        elif s.startswith(b'\n'):
            s = s[1:]
        j = s.rfind(b'endstream')
        s = s[:j]
        if b'/FlateDecode' in v[:i]:
            s = zlib.decompressobj().decompress(s)
        return s

    def pages(self):
        cat = self.objs[1]
        m = re.search(rb'/Pages\s+(\d+)', cat)
        kids = re.search(rb'/Kids\s*\[([^\]]*)\]', self.objs[int(m.group(1))]).group(1)
        return [int(x) for x in re.findall(rb'(\d+)\s+0\s+R', kids)]

    # ---- fonts
    def font(self, n):
        if n in self._fonts:
            return self._fonts[n]
        v = self.objs[n]
        two = b'/Type0' in v
        cmap = {}
        m = re.search(rb'/ToUnicode\s+(\d+)', v)
        if m:
            s = self.stream(int(m.group(1))).decode('latin1')
            for blk in re.findall(r'beginbfchar(.*?)endbfchar', s, re.S):
                for a, b in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>', blk):
                    cmap[int(a, 16)] = _hex2u(b)
            for blk in re.findall(r'beginbfrange(.*?)endbfrange', s, re.S):
                for a, b, c in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]+>|\[[^\]]*\])', blk):
                    a = int(a, 16); b = int(b, 16)
                    if c.startswith('<'):
                        base = int(c[1:-1], 16)
                        for k in range(a, b + 1):
                            cmap[k] = chr(base + k - a)
                    else:
                        arr = re.findall(r'<([0-9A-Fa-f]+)>', c)
                        for k, h in zip(range(a, b + 1), arr):
                            cmap[k] = _hex2u(h)
        widths = {}; dw = 1000.0
        if two:
            dm = re.search(rb'/DescendantFonts\s*\[\s*(\d+)', v)
            dv = self.objs[int(dm.group(1))]
            m2 = re.search(rb'/DW\s+([\d.]+)', dv)
            if m2: dw = float(m2.group(1))
            m2 = re.search(rb'/W\s*\[(.*)\]', dv, re.S)
            if m2:
                toks = re.findall(rb'\[[^\]]*\]|[\d.]+', m2.group(1))
                i = 0
                while i < len(toks):
                    a0 = int(toks[i])
                    if toks[i + 1].startswith(b'['):
                        for k, wv in enumerate(re.findall(rb'[\d.]+', toks[i + 1])):
                            widths[a0 + k] = float(wv)
                        i += 2
                    else:
                        b0 = int(toks[i + 1]); wv = float(toks[i + 2])
                        for k in range(a0, b0 + 1): widths[k] = wv
                        i += 3
        else:
            fc = re.search(rb'/FirstChar\s+(\d+)', v)
            wm = re.search(rb'/Widths\s*(?:(\d+)\s+0\s+R|\[([^\]]*)\])', v)
            if fc and wm:
                arr = self.objs[int(wm.group(1))] if wm.group(1) else wm.group(2)
                for k, wv in enumerate(re.findall(rb'[\d.]+', arr)):
                    widths[int(fc.group(1)) + k] = float(wv)
        f = {'two': two, 'cmap': cmap, 'type3': b'/Type3' in v, 'w': widths, 'dw': dw}
        self._fonts[n] = f
        return f

    def page_items(self, pno):
        """pno: 0부터. 반환 (texts, segs, rects, curves)"""
        pobj = self.pages()[pno]
        v = self.objs[pobj]
        cont = re.search(rb'/Contents\s+(\d+)', v)
        data = self.stream(int(cont.group(1)))
        fontmap = {k.decode(): int(n) for k, n in re.findall(rb'/(\w+)\s+(\d+)\s+0\s+R', re.search(rb'/Font\s*<<(.*?)>>', v, re.S).group(1))}
        H = 841.0
        texts, segs, rects, curves = [], [], [], []
        toks = _tokens(data)
        stack = []
        ctm = [1, 0, 0, 1, 0, 0]
        gs_stack = []
        fill = (0, 0, 0); stroke = (0, 0, 0); lw = 1; dash = []; tz = 100.0
        tm = [1, 0, 0, 1, 0, 0]; tlm = tm[:]
        font = None; fsize = 0; fname = None; tr = 0
        path = []; cur = None
        for t in toks:
            if not isinstance(t, _Op):
                stack.append(t); continue
            op = t.s
            a = stack; stack = []
            if op == 'q':
                gs_stack.append((ctm[:], fill, stroke, lw, dash, tz))
            elif op == 'Q':
                if gs_stack:
                    ctm, fill, stroke, lw, dash, tz = gs_stack.pop()
            elif op == 'cm':
                ctm = _mul([_num(x) for x in a[-6:]], ctm)
            elif op == 'rg':
                fill = tuple(_num(x) for x in a[-3:])
            elif op == 'RG':
                stroke = tuple(_num(x) for x in a[-3:])
            elif op == 'g':
                g = _num(a[-1]); fill = (g, g, g)
            elif op == 'G':
                g = _num(a[-1]); stroke = (g, g, g)
            elif op == 'd':
                dash = [_num(z) * abs(ctm[0]) for z in (a[-2] if isinstance(a[-2], list) else [])]
            elif op == 'w':
                lw = _num(a[-1])
            elif op == 'BT':
                tm = [1, 0, 0, 1, 0, 0]; tlm = tm[:]
            elif op == 'Tf':
                fname = a[-2]; fsize = _num(a[-1]); font = self.font(fontmap[fname[1:]]) if fname[1:] in fontmap else None
            elif op == 'Tz':
                tz = _num(a[-1])
            elif op == 'Tr':
                tr = int(_num(a[-1]))
            elif op == 'Tm':
                tm = [_num(x) for x in a[-6:]]; tlm = tm[:]
            elif op == 'c':
                cur = (_num(a[-2]), _num(a[-1]))
                if path:
                    path[-1].append(('c', (_num(a[-6]), _num(a[-5])), (_num(a[-4]), _num(a[-3])), cur))
            elif op == 'Td' or op == 'TD':
                tlm = _mul([1, 0, 0, 1, _num(a[-2]), _num(a[-1])], tlm); tm = tlm[:]
            elif op in ('TJ', 'Tj'):
                arr = a[-1] if op == 'TJ' else [a[-1]]
                s = ''
                adv = 0.0; codes = []
                for el in arr:
                    if isinstance(el, bytes) and font:
                        if font['two']:
                            for i in range(0, len(el) - 1, 2):
                                cd = el[i] * 256 + el[i + 1]
                                s += font['cmap'].get(cd, '?'); codes.append(cd)
                                adv += font['w'].get(cd, font['dw'])
                        else:
                            for c in el:
                                s += font['cmap'].get(c, '?'); codes.append(c)
                                adv += font['w'].get(c, 1000)
                    elif not isinstance(el, bytes):
                        try:
                            adv -= float(el)
                        except Exception:
                            pass
                m = _mul(tm, ctm)
                x = m[4]; y = H - m[5]
                size = abs(fsize * m[3]) if m[3] else abs(fsize * m[1])
                texts.append({'x': round(x, 2), 'y': round(y, 2), 'size': round(size, 2), 'color': fill,
                              'font': fname, 'text': s, 'rot': abs(m[1]) > abs(m[0]),
                              'w': round(adv / 1000.0 * size * tz / 100.0, 3), 'tz': tz, 'codes': codes, 'tr': tr, 'seq': len(texts) + len(segs) + len(rects) + len(curves)})
            elif op == 'm':
                cur = (_num(a[-2]), _num(a[-1])); path.append([cur])
            elif op == 'l':
                cur = (_num(a[-2]), _num(a[-1]))
                if path: path[-1].append(cur)
            elif op == 're':
                x, y, w, h = [_num(z) for z in a[-4:]]
                path.append([(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)])
            elif op in ('S', 's'):
                for sp in path:
                    if any(isinstance(p, tuple) and p and p[0] == 'c' for p in sp):
                        pts = []
                        for p in sp:
                            if p and p[0] == 'c':
                                pts += [p[1], p[2], p[3]]
                            else:
                                pts.append(p)
                        pts = [_apply(ctm, p) for p in pts]
                        xs = [p[0] for p in pts]; ys = [H - p[1] for p in pts]
                        curves.append((round(min(xs), 2), round(min(ys), 2), round(max(xs), 2), round(max(ys), 2), lw * abs(ctm[0]), stroke))
                        continue
                    pts = [_apply(ctm, p) for p in sp]
                    for p1, p2 in zip(pts, pts[1:]):
                        segs.append((round(p1[0], 2), round(H - p1[1], 2), round(p2[0], 2), round(H - p2[1], 2), lw * abs(ctm[0]), stroke, dash, len(texts) + len(segs) + len(rects) + len(curves)))
                path = []
            elif op in ('f', 'f*', 'F', 'B', 'B*'):
                for sp in path:
                    pts = [_apply(ctm, p) for p in sp]
                    xs = [p[0] for p in pts]; ys = [H - p[1] for p in pts]
                    rects.append((round(min(xs), 2), round(min(ys), 2), round(max(xs), 2), round(max(ys), 2), fill, len(texts) + len(segs) + len(rects) + len(curves)))
                path = []
            elif op == 'n' or op == 'W' or op == 'W*':
                if op == 'n':
                    path = []
            elif op == 'h':
                pass
        return texts, segs, rects, curves


class _Op:
    def __init__(self, s):
        self.s = s

    def __repr__(self):
        return 'Op(%s)' % self.s


def _hex2u(h):
    b = bytes.fromhex(h)
    try:
        return b.decode('utf-16-be')
    except Exception:
        return '?'


def _mul(a, b):
    return [a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
            a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
            a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]]


def _apply(m, p):
    return (p[0] * m[0] + p[1] * m[2] + m[4], p[0] * m[1] + p[1] * m[3] + m[5])


_tokre = re.compile(rb'\s*(?:(%[^\n]*)|(\[)|(\])|(<<)|(>>)|<([0-9A-Fa-f\s]*)>|(\()|(/[^\s/\[\]()<>{}%]*)|([+-]?(?:\d+\.?\d*|\.\d+))|([A-Za-z\'"*0-9]+))')


def _tokens(data):
    out = []
    stack = [out]
    i = 0; n = len(data)
    while i < n:
        m = _tokre.match(data, i)
        if not m or m.end() == i:
            i += 1; continue
        i = m.end()
        if m.group(1):
            continue
        if m.group(2):
            stack.append([]); continue
        if m.group(3):
            arr = stack.pop(); stack[-1].append(arr); continue
        if m.group(4) or m.group(5):
            continue
        if m.group(6) is not None:
            stack[-1].append(bytes.fromhex(re.sub(rb'\s', b'', m.group(6)).decode())); continue
        if m.group(7):
            # literal string
            depth = 1; buf = bytearray()
            while i < n and depth:
                c = data[i]
                if c == 0x5c:
                    nx = data[i + 1]
                    esc = {0x6e: 10, 0x72: 13, 0x74: 9, 0x62: 8, 0x66: 12}
                    if nx in esc:
                        buf.append(esc[nx]); i += 2
                    elif 0x30 <= nx <= 0x37:
                        j = i + 1; o = b''
                        while j < n and len(o) < 3 and 0x30 <= data[j] <= 0x37:
                            o += bytes([data[j]]); j += 1
                        buf.append(int(o, 8) & 255); i = j
                    else:
                        buf.append(nx); i += 2
                    continue
                if c == 0x28: depth += 1
                if c == 0x29:
                    depth -= 1
                    if depth == 0:
                        i += 1; break
                buf.append(c); i += 1
            stack[-1].append(bytes(buf)); continue
        if m.group(8):
            stack[-1].append(m.group(8).decode('latin1')); continue
        if m.group(9):
            stack[-1].append(m.group(9).decode()); continue
        if m.group(10):
            stack[-1].append(_Op(m.group(10).decode('latin1'))); continue
    return out
