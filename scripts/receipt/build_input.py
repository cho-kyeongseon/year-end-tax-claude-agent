# -*- coding: utf-8 -*-
"""B 계산결과 json(+A 직원별자료.md, 직원 정보 json) -> 영수증 입력 json(schema.md) 변환기.

실행:
  python scripts/receipt/build_input.py --b <02_B_계산결과.json> --a <01_A_직원별자료.md>
      --info <직원정보.json> --out <영수증입력.json> [--only 정유진,김도현]

값의 출처(칸마다 아래 주석에 적음)
  [B]    02_B_계산결과.json 의 직원.<성명>.항목 (B가 고른 적용방식의 값)
  [A]    01_A_직원별자료.md 의 표(급여·4대보험·종(전)·보장성·의료비·신용카드)
  [INFO] 직원정보 json (원자료에 없어 이번에는 정답 PDF 에서 옮긴 인적사항·근무기간·지급일)
  [계산] 위 값을 더하거나 나눈 서식상 합계·인원수·실효세율 (세법 판단 없음, 아래 규칙만)
B 값과 A 에서 다시 만든 값이 어긋나면 경고만 내고 B 값을 쓴다(계산 파일은 고치지 않는다).
"""
import argparse
import json
import re
import sys

YEAR = 2026


def num(s):
    s = str(s).strip()
    m = re.match(r'^-?[\d,]+', s)
    return int(m.group(0).replace(',', '')) if m else None


# ------------------------------------------------------------ A 자료 읽기
def parse_tables(text):
    """마크다운 표들을 [(헤더, [행...]), ...] 로"""
    tables, cur = [], None
    for line in text.split('\n'):
        t = line.strip()
        if t.startswith('|') and t.endswith('|'):
            cells = [c.strip() for c in t.strip('|').split('|')]
            if cur is None:
                cur = (cells, [])
            elif all(re.match(r'^:?-+:?$', c) for c in cells if c):
                continue
            else:
                cur[1].append(cells)
        else:
            if cur is not None:
                tables.append(cur)
                cur = None
    if cur is not None:
        tables.append(cur)
    return tables


def a_sections(md):
    """### 4-N. 성명 (...) 단위로 자르기"""
    out = {}
    for m in re.finditer(r'^### 4-\d+\.\s*(\S+)[^\n]*\n(.*?)(?=^### |^## |\Z)', md, re.S | re.M):
        out[m.group(1)] = m.group(2)
    return out


def parse_a(sec):
    A = {'pay': {}, 'ins': {}, 'prev': None, 'deps': [], 'cover': [], 'med': [], 'med_ins': [], 'card': {}}
    for head, rows in parse_tables(sec):
        h = ' '.join(head)
        if head[0] == '항목' and '금액' in h:            # **급여** 표
            for r in rows:
                A['pay'][r[0]] = num(r[1])
        elif head[0] == '항목' and '간소화' in h:          # **4대보험** 표
            gi = [i for i, c in enumerate(head) if '간소화' in c][0]
            for r in rows:
                A['ins'][r[0]] = {'payroll': num(r[1]), 'nts': num(r[gi]) if num(r[gi]) is not None else None}
        elif head[0] == '항목' and '내용' in h:            # **종(전) 근무지** 표
            A['prev'] = {r[0]: r[1] for r in rows}
        elif '피보험자' in h:                              # 보장성보험 표
            for r in rows:
                A['cover'].append((r[2], num(r[3])))
        elif head[0] == '환자':                            # 의료비 표
            for r in rows:
                A['med'].append((r[0], r[2], num(r[3])))
        elif head[0] == '구분' and '전통시장' in h:        # 신용카드 등 표
            idx = {c: i for i, c in enumerate(head)}
            for r in rows:
                if num(r[idx['일반']]) is None:
                    continue  # '미확인'
                A['card'][r[0]] = {k: num(r[idx[k]]) or 0 for k in ('일반', '전통시장', '대중교통', '문화체육')}
    # 한 줄로 적힌 항목
    for m in re.finditer(r'보장성보험:\s*[^\n]*?피보험자\s*(\S+)\s*/\s*([\d,]+)', sec):
        A['cover'].append((m.group(1), num(m.group(2))))
    for m in re.finditer(r'- 의료비:\s*(\S+)\s*/\s*\S+\s*/\s*(\S+)\s*/\s*([\d,]+)', sec):
        A['med'].append((m.group(1), m.group(2), num(m.group(3))))
    for m in re.finditer(r'실손의료보험금 수령:\s*(\S+?)\(피보험자\)\s*([\d,]+)', sec):
        A['med_ins'].append((m.group(1), num(m.group(2))))
    # 부양가족(간소화에 나온 사람): 성명 주민번호(마스킹) (YYYY년생)
    rel_txt = ' '.join(re.findall(r'"([^"]*)"', sec))
    for m in re.finditer(r'([가-힣]{2,4})\s+(\d{6}-\d\*{6})\s*\((\d{4})년생', sec):
        name = m.group(1)
        if any(d['name'] == name for d in A['deps']):
            continue
        rm = re.search(r'(아들|딸|자녀|배우자|아버지|어머니|부친|모친)\s*' + name, rel_txt + ' ' + sec)
        rel = {'아들': 4, '딸': 4, '자녀': 4, '배우자': 3, '아버지': 1, '어머니': 1, '부친': 1, '모친': 1}.get(rm.group(1) if rm else '', 4)
        A['deps'].append({'name': name, 'rrn': m.group(2), 'birth': int(m.group(3)), 'rel': rel})
    return A


# ------------------------------------------------------------ 변환
def nz(v):
    """0 은 빈칸으로"""
    return v if v else None


def build(name, B, A, info, warn):
    it = B['항목']
    rec = {'emp': {'name': name, 'rrn': info.get('rrn'), 'address': info.get('address')},   # [INFO]
           'header': {'kind': '영수증', 'copy': '소득자', 'residence': info.get('residence', 1),
                      'nationality_type': info.get('nationality_type', 1), 'householder': info.get('householder'),
                      'settlement': info.get('settlement', 2 if '퇴사' in B.get('구분', '') else 1)},
           'pay_date': info.get('pay_date')}
    std = (it.get('표준세액공제') or 0) > 0   # 표준세액공제 방식이면 특별소득·세액공제 칸은 비운다

    # ---- 1쪽 Ⅰ. 근무처별 소득명세
    cur_sal = A['pay'].get('과세급여 합계') or 0                      # [A] 급여 표
    rec['n11'] = {'cur': {'from': info.get('work_from', '%d-01-01' % YEAR), 'to': info.get('work_to', '%d-12-31' % YEAR)}}  # [INFO]
    rec['n13'] = {'cur': cur_sal}
    nt = {'n18_5': {'label': 'P01 식대', 'cur': A['pay'].get('비과세 식대') or 0},   # [A] 식대 -> ⑱-5 P01
          'n18_2': {'cur': A['pay'].get('비과세 보육') or 0},                          # [A] 보육수당 -> ⑱-2 Q0X
          'n18_1': {'cur': A['pay'].get('비과세 연장') or 0}}                          # [A] 생산직 연장 -> ⑱-1 O0X
    # 자가운전보조금은 지급명세서 작성 대상 비과세가 아니어서 적지 않는다(소득세법 시행령 §214①)
    prev = A['prev']
    rec['n09'], rec['n10'] = {}, {}
    if prev:                                                           # [A] 종(전) 근무지 표
        pname = prev.get('근무처', '').split('(')[0].strip()
        bz = re.search(r'\d{3}-\d{2}-\d{5}', prev.get('근무처', ''))
        per = re.findall(r'\d{4}\.\d{2}\.\d{2}', prev.get('근무기간', ''))
        psal = num(prev.get('과세급여(급여 계)', '')) or 0
        rec['n09']['prev1'] = pname
        rec['n10']['prev1'] = bz.group(0) if bz else None
        if len(per) == 2:
            rec['n11']['prev1'] = {'from': per[0], 'to': per[1]}
        rec['n13']['prev1'] = psal
        pm = re.search(r'식대\(P01\)\s*([\d,]+)', prev.get('비과세', ''))
        if pm:
            nt['n18_5']['prev1'] = num(pm.group(1))
    cols = [c for c in ('cur', 'prev1') if c in rec['n13']]
    rec['n13']['total'] = sum(rec['n13'][c] for c in cols)               # [계산] 합계
    rec['n16'] = dict(rec['n13'])                                      # ⑯ 계 = ⑬ (상여 등 자료 없음)
    if rec['n16']['total'] != it['㉑총급여']:
        warn.append('%s: ⑯ 계 %s ≠ B ㉑ %s' % (name, rec['n16']['total'], it['㉑총급여']))
    n20 = {}
    for k, row in nt.items():
        vals = {c: row.get(c) or 0 for c in cols}
        if not any(vals.values()):
            continue
        out = {c: v for c, v in vals.items() if v}
        out['total'] = sum(vals.values())
        if 'label' in row:
            out['label'] = row['label']
        rec[k] = out
        for c, v in vals.items():
            n20[c] = n20.get(c, 0) + v
    if n20:
        rec['n20'] = {c: v for c, v in n20.items() if v}
        rec['n20']['total'] = sum(n20.values())                        # [계산] 비과세 계
    # 감면(조특법 §30): 감면기간 = 주(현) 근무기간, 감면소득 = 주(현) 급여 (B: 감면액=산출세액×현직장급여/총급여×90%)
    if it.get('세액감면(조특법)'):
        rec['n12'] = {'cur': dict(rec['n11']['cur'])}
        rec['n20_1'] = {'cur': cur_sal, 'total': cur_sal}

    # ---- 1쪽 Ⅲ. 세액명세 [B]
    rec['n71'] = {'income': it['(71)결정세액'], 'local': it['지방소득세_결정세액']}
    if prev and (it.get('(72)종(전)근무지기납부세액') or it.get('지방소득세_종(전)기납부')):
        rec['n72'] = [{'name': rec['n09']['prev1'], 'bizno': rec['n10']['prev1'],
                       'income': it['(72)종(전)근무지기납부세액'], 'local': it['지방소득세_종(전)기납부']}]
    rec['n73'] = {'income': it['(73)주(현)근무지기납부세액'], 'local': it['지방소득세_주(현)기납부']}
    rec['n75'] = {'income': it['(75)차감징수세액'], 'local': it['지방소득세_차감징수세액']}

    # ---- 2쪽 Ⅳ. 정산명세 [B]
    for k, bk in [('n21', '㉑총급여'), ('n22', '㉒근로소득공제'), ('n23', '㉓근로소득금액'), ('n24', '㉔본인공제'),
                  ('n25', '㉕배우자공제'), ('n26', '㉖부양가족공제'), ('n27', '㉗경로우대공제'), ('n28', '㉘장애인공제'),
                  ('n29', '㉙부녀자공제'), ('n30', '㉚한부모공제'), ('n36', '㊱차감소득금액'), ('n41', '㊶신용카드등소득공제'),
                  ('n47', '㊼과세표준'), ('n48', '㊽산출세액'), ('n49', '세액감면(소득세법)'), ('n51', '세액감면(조특법)'),
                  ('n54', '근로소득세액공제'), ('n65', '표준세액공제'), ('n70', '(70)세액공제계'), ('n71_p2', '(71)결정세액')]:
        rec[k] = nz(it.get(bk))
    if not it.get('(71)결정세액'):
        # 결정세액 0: 2쪽 ⑦①은 빈칸(정답 서식과 같음). None 이면 생성기가 1쪽 n71.income(0)을 끌어와 '0'을 찍으므로 '' 로 둔다.
        rec['n71_p2'] = ''
    for k, unit in (('n26', 1500000), ('n27', 1000000), ('n28', 2000000)):  # [계산] 인원 = 공제액 ÷ 1인당 금액
        if rec[k]:
            rec[k + '_count'] = rec[k] // unit
    ins = A['ins']
    if it.get('㉛국민연금보험료공제'):
        rec['n31'] = {'target': (ins.get('국민연금') or {}).get('nts') or it['㉛국민연금보험료공제'],  # [A] 간소화 국민연금
                      'deduct': it['㉛국민연금보험료공제']}                                          # [B]
    hb = it.get('㉝건강·고용보험료공제') or 0
    if hb:  # [B] 합계를 [A] 건강+장기요양 / 고용으로 나눔
        h = (ins.get('건강+장기요양') or {}); e = (ins.get('고용') or {})
        hv = h.get('nts') if h.get('nts') is not None else h.get('payroll') or 0
        ev = e.get('nts') if e.get('nts') is not None else e.get('payroll') or 0
        if hv + ev != hb:
            warn.append('%s: B ㉝ %s ≠ A 건강+고용 %s' % (name, hb, hv + ev))
        if hv:
            rec['n33a'] = {'target': hv, 'deduct': hv}
        if ev:
            rec['n33b'] = {'target': ev, 'deduct': ev}
    if it.get('㉞주택자금공제'):
        rec['n34a'] = {'lender': it['㉞주택자금공제']}
    rec['n35'] = nz(hb + (it.get('㉞주택자금공제') or 0))               # [계산] 특별소득공제 계
    rec['n45'] = nz(it.get('㊶신용카드등소득공제'))                      # [계산] 그 밖의 소득공제 계(㊶ 뿐)
    rec['n53'] = nz((it.get('세액감면(소득세법)') or 0) + (it.get('세액감면(조특법)') or 0))  # [계산] 감면 계

    # ---- 3쪽 사람 목록: 본인 + A 간소화에 나온 가족 중 B 공제제외(기본공제)에 이름이 없는 사람
    excl = ' '.join(B.get('공제제외') or [])
    deps = [d for d in A['deps'] if not re.search(d['name'] + r'[^,\n]*기본공제', excl)]
    if len(deps) != (rec.get('n26_count') or 0) + (1 if rec.get('n25') else 0):
        warn.append('%s: A 가족 %d명 ≠ B 공제 인원 %s' % (name, len(deps), rec.get('n26_count')))
    for d in deps:
        age = YEAR - d['birth']
        d['child'] = d['rel'] == 4 and 8 <= age <= 20     # 자녀세액공제 대상(8세 이상)
        d['special'] = age <= 6 or age >= 65             # 의료비 6세이하·65세이상 칸
    child_n = sum(1 for d in deps if d['child'])
    if it.get('자녀세액공제'):
        rec['n56'] = {'child': it['자녀세액공제'], 'child_count': child_n or None}

    # 보장성·의료비 (B 세액공제액 + [A]에서 다시 만든 공제대상금액)
    who = [name] + [d['name'] for d in deps]
    cover = {p: sum(v for n, v in A['cover'] if n == p) for p in who}
    medg, meds = {}, {}
    for p, kind, v in A['med']:
        if p not in who:
            continue
        if '안경' in kind:
            v = min(v, 500000)                           # 안경·콘택트렌즈 1인 50만 한도(B 공제제외와 같은 규칙)
        dep = next((d for d in deps if d['name'] == p), None)
        tgt = meds if dep and dep['special'] else medg
        tgt[p] = tgt.get(p, 0) + v
    medins = {p: v for p, v in A['med_ins'] if p in who}
    if it.get('보장성보험료세액공제'):
        t = min(sum(cover.values()), 1000000)
        rec['n60a'] = {'target': t, 'credit': it['보장성보험료세액공제']}
        if round(t * 0.12) != it['보장성보험료세액공제']:
            warn.append('%s: 보장성 대상 %s×12%% ≠ B %s' % (name, t, it['보장성보험료세액공제']))
    if it.get('의료비세액공제'):
        t = max(0, sum(medg.values()) + sum(meds.values()) - sum(medins.values()) - int(it['㉑총급여'] * 0.03))
        rec['n61'] = {'target': t, 'credit': it['의료비세액공제']}
        if round(t * 0.15) != it['의료비세액공제']:
            warn.append('%s: 의료비 대상 %s×15%% ≠ B %s' % (name, t, it['의료비세액공제']))
    for bk in ('교육비세액공제', '기부금세액공제', '연금계좌세액공제'):
        if it.get(bk):
            warn.append('%s: B %s %s — 공제대상금액 자료가 없어 세액공제액만 칸에 넣지 못함' % (name, bk, it[bk]))
    rec['n64'] = nz(sum(it.get(k) or 0 for k in ('보장성보험료세액공제', '의료비세액공제', '교육비세액공제', '기부금세액공제')))
    rec['n80'] = round(it['(71)결정세액'] / it['㉑총급여'] * 100, 1) if it['㉑총급여'] else None   # [계산] 실효세율

    # ---- 3쪽 ⑦⑥ 명세 (간소화가 있으면 '국세청' 줄, 급여자료만 있으면 '기타' 줄)
    has_nts = any((v or {}).get('nts') for v in ins.values())
    src = 'nts' if has_nts else 'etc'

    def insv(k):
        v = ins.get(k) or {}
        return v.get('nts') if has_nts else v.get('payroll')
    persons = []
    self_p = {'name': name, 'foreign': 1, 'woman': True if it.get('㉙부녀자공제') else None,
              'single_parent': True if it.get('㉚한부모공제') else None,
              src: {'ins_health': nz(insv('건강+장기요양')), 'ins_employ': nz(insv('고용')), 'ins_cover': nz(cover.get(name)),
                    'med_general': nz(medg.get(name)), 'med_insurance': nz(medins.get(name))}}
    cd = A['card']
    if cd:
        self_p['card'] = {'nts': {'credit': nz((cd.get('신용카드') or {}).get('일반')), 'debit': nz((cd.get('직불카드 등') or {}).get('일반')),
                                  'cash': nz((cd.get('현금영수증') or {}).get('일반')),
                                  'culture': nz(sum(v.get('문화체육', 0) for v in cd.values())),
                                  'market': nz(sum(v.get('전통시장', 0) for v in cd.values())),
                                  'transit': nz(sum(v.get('대중교통', 0) for v in cd.values()))}}
    persons.append(self_p)
    for d in deps:
        persons.append({'rel': d['rel'], 'name': d['name'], 'foreign': 1, 'rrn': d['rrn'], 'basic': True,
                        'child': True if d['child'] else None,
                        'nts': {'ins_cover': nz(cover.get(d['name'])), 'med_general': nz(medg.get(d['name'])),
                                'med_special': nz(meds.get(d['name'])), 'med_insurance': nz(medins.get(d['name']))}})
    total = {}
    for p in persons:
        for s in ('nts', 'etc'):
            for k, v in (p.get(s) or {}).items():
                if v:
                    total.setdefault(s, {})[k] = total.get(s, {}).get(k, 0) + v
    counts = {'basic': len(persons), 'woman': 1 if it.get('㉙부녀자공제') else None,
              'single_parent': 1 if it.get('㉚한부모공제') else None, 'child': child_n or None}
    rec['n76'] = {'counts': counts, 'total': total, 'persons': persons,
                  'card_total': {'nts': dict(self_p.get('card', {}).get('nts', {}))}}
    return rec


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--b', required=True)
    ap.add_argument('--a', required=True)
    ap.add_argument('--info', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--only', default='')
    a = ap.parse_args()
    bj = json.load(open(a.b, encoding='utf-8'))
    secs = a_sections(open(a.a, encoding='utf-8').read())
    info = json.load(open(a.info, encoding='utf-8'))
    only = [x for x in a.only.split(',') if x] or [k for k in info if not k.startswith('_')]
    warn, emps = [], []
    for name in only:
        emps.append(build(name, bj['직원'][name], parse_a(secs[name]), info.get(name, {}), warn))
    out = {'_설명': 'build_input.py 가 B 계산결과·A 직원별자료·직원정보에서 만든 영수증 입력(schema.md)', 'year': bj.get('귀속연도', YEAR),
           'employees': emps}
    json.dump(out, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    sys.stdout.buffer.write(('wrote %s (%d명)\n' % (a.out, len(emps)) + ''.join('경고: %s\n' % w for w in warn)).encode('utf-8'))


if __name__ == '__main__':
    main()
