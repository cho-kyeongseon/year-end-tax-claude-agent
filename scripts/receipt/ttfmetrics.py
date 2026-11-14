# -*- coding: utf-8 -*-
"""TrueType 글꼴(.ttf/.ttc)의 글자 폭을 표준 라이브러리로 읽는다.

값(파란 글씨)을 칸 폭에 맞춰 줄일 때 글자 폭을 재는 데 쓴다.
"""
import os
import struct

_CACHE = {}


class Metrics:
    def __init__(self, path, index=0):
        d = open(path, 'rb').read()
        off = 0
        if d[:4] == b'ttcf':
            n = struct.unpack('>I', d[8:12])[0]
            off = struct.unpack('>I', d[12 + 4 * min(index, n - 1):16 + 4 * min(index, n - 1)])[0]
        numtab = struct.unpack('>H', d[off + 4:off + 6])[0]
        tabs = {}
        for i in range(numtab):
            rec = d[off + 12 + 16 * i: off + 28 + 16 * i]
            tag, _, o, ln = struct.unpack('>4sIII', rec)
            tabs[tag.decode('latin1')] = (o, ln)
        self.upm = struct.unpack('>H', d[tabs['head'][0] + 18:tabs['head'][0] + 20])[0]
        nhm = struct.unpack('>H', d[tabs['hhea'][0] + 34:tabs['hhea'][0] + 36])[0]
        ho = tabs['hmtx'][0]
        self.adv = [struct.unpack('>H', d[ho + 4 * i:ho + 4 * i + 2])[0] for i in range(nhm)]
        self.cmap = {}
        co = tabs['cmap'][0]
        n = struct.unpack('>H', d[co + 2:co + 4])[0]
        best = None
        for i in range(n):
            pid, eid, so = struct.unpack('>HHI', d[co + 4 + 8 * i: co + 12 + 8 * i])
            fmt = struct.unpack('>H', d[co + so:co + so + 2])[0]
            if pid == 3 and eid in (1, 10) and fmt in (4, 12):
                if best is None or fmt == 12:
                    best = (co + so, fmt)
        if best:
            o, fmt = best
            if fmt == 4:
                segx2 = struct.unpack('>H', d[o + 6:o + 8])[0]
                sc = segx2 // 2
                ends = struct.unpack('>%dH' % sc, d[o + 14:o + 14 + segx2])
                starts = struct.unpack('>%dH' % sc, d[o + 16 + segx2:o + 16 + 2 * segx2])
                deltas = struct.unpack('>%dh' % sc, d[o + 16 + 2 * segx2:o + 16 + 3 * segx2])
                ro = o + 16 + 3 * segx2
                ranges = struct.unpack('>%dH' % sc, d[ro:ro + segx2])
                for k in range(sc):
                    for c in range(starts[k], ends[k] + 1):
                        if c == 0xFFFF:
                            continue
                        if ranges[k] == 0:
                            g = (c + deltas[k]) & 0xFFFF
                        else:
                            gi = ro + 2 * k + ranges[k] + 2 * (c - starts[k])
                            g = struct.unpack('>H', d[gi:gi + 2])[0]
                            if g:
                                g = (g + deltas[k]) & 0xFFFF
                        self.cmap[c] = g
            else:
                ng = struct.unpack('>I', d[o + 12:o + 16])[0]
                for k in range(ng):
                    s, e, g = struct.unpack('>III', d[o + 16 + 12 * k:o + 28 + 12 * k])
                    for c in range(s, e + 1):
                        self.cmap[c] = g + c - s

    def width(self, text, size):
        tot = 0
        for ch in text:
            g = self.cmap.get(ord(ch), 0)
            tot += self.adv[g] if g < len(self.adv) else self.adv[-1]
        return tot * size / self.upm


def metrics(name='malgun.ttf'):
    if name not in _CACHE:
        p = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts', name)
        try:
            _CACHE[name] = Metrics(p)
        except Exception:
            _CACHE[name] = None
    return _CACHE[name]


def text_width(text, size, name='malgun.ttf'):
    m = metrics(name)
    if m is None:  # 글꼴이 없으면 대략값(한글 1em, 그 밖 0.55em)
        return sum(size if ord(c) > 0x2E80 else size * 0.55 for c in text)
    return m.width(text, size)
