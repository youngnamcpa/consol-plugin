# -*- coding: utf-8 -*-
"""독립 손계산(외부차이 이연법인세와 하향 미실현 차감 정책, KC-DTX-013).

엔진 모듈을 import 하지 않는다. 입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값}.
범위: 지배기업 P 와 국내 종속기업 S 하나, 회사 시트 투자 일시적차이 인식 Y, 첫 기준일이 속한 회계연도 첫날 취득,
잔액 마감전, PPA·배당·처분·지분변동·OCI 없음, 내부거래는 미실현_재고(P 와 S 사이)만. 범위 밖이면 ValueError.

기호  p = 지분율, n = 1 - p, tP·tS = 회사 세율, r·B = 투자 일시적차이 세율·세무기준액(공란이면 지배기업 세율·취득원가)
  영업권 GW = 취득원가 - p x 취득일 자본
  기말 미실현 재고 u(판매, 매입), 세효과 = r0(u x 매입회사 세율)  (이연법인세자산, 차변 +)
  상향 세후 잔액 up = u(S->P) - r0(u x tP), 하향 잔액 d = u(P->S), 하향 세후 dn = d - r0(d x tS)
  차감액 X = 0(none, 공란) | d(pretax) | dn(after_tax)
  장부금액 CA = r0(p x (S 순자산 - up)) + GW - X,  외부차이 이연법인세 = -r0((CA - B) x r)  (대변 -)
  연결순이익 = NI_P + NI_S - Δ(미실현 합계) + Δ(미실현 세효과) + Δ(외부차이 이연법인세)
  비지배귀속 = n x (NI_S - Δ상향 미실현 + Δ상향 세효과),  법인세비용 = 회사 법인세비용 합 - Δ미실현 세효과 - Δ외부차이 이연법인세
"""
import datetime as dt
import math


def r0(x):
    return int(math.floor(abs(x) + 0.5)) * (1 if x >= 0 else -1)


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _n(v, d=0.0):
    return d if v in (None, '') else float(v)


def expect(spec, keys):
    st = spec.get('설정', {})
    if not str(st.get('잔액 기준(마감전/마감후)', '마감전')).startswith('마감전'):
        raise ValueError('마감전만')
    for sh in ('PPA', '배당', '지분변동', '미실현_유형자산', '소유관계', '우선주', '관계기업', '수기조정'):
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    co = {r[0]: r for r in spec['회사']}
    parent = st.get('지배기업 회사코드', 'P')
    subs = [c for c, r in co.items() if str(r[2]).startswith('종속')]
    if len(subs) != 1:
        raise ValueError('종속기업 하나만')
    s = subs[0]
    rs, rp = co[s], co[parent]
    if rs[3] not in (None, '', 'KRW') or str(rs[14]).upper() != 'Y' or (len(rs) > 10 and rs[10]):
        raise ValueError('국내, 외부차이 Y, 처분 없음만')
    p, tS, tP = float(rs[5]), _n(rs[4]), _n(rp[4])
    cost = float(rs[8])
    B = _n(rs[15], cost)
    r = _n(rs[16], tP)
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    acq = _d(rs[7])
    if acq != dt.date(dates[0].year, 1, 1) or any(d.month != 12 or d.day != 31 for d in dates):
        raise ValueError('첫 회계연도 첫날 취득, 연말 기준일만')
    pol = dict((a, b) for a, b in (spec.get('정책') or [])).get('outside_basis_downstream') or 'none'
    if pol not in ('none', 'pretax', 'after_tax'):
        raise ValueError('정책 값')
    bal = {}
    for b in spec['잔액']:
        bal[(b[0], b[1])] = (b[3], [float(v or 0) for v in b[4:]])
    eq0 = sum(float(v) for c, a, v, *_ in spec.get('취득시 자본', []) if c == s)
    gw = cost - r0(p * eq0)
    u = {}
    for row in spec.get('미실현_재고', []):
        k, sel, buy, inv, mg = int(row[0]) - 1, row[1], row[2], float(row[3]), float(row[4])
        if {sel, buy} != {parent, s}:
            raise ValueError('P 와 S 사이 미실현만')
        u[(k, sel)] = u.get((k, sel), 0) + r0(inv * mg)

    def ni(c, k):
        return sum((-v[k] if t == '수익' else v[k] if t == '비용' else 0) * -1 for (cc, _), (t, v) in bal.items() if cc == c)

    def tax_exp(c, k):
        return sum(v[k] for (cc, a), (t, v) in bal.items() if cc == c and t == '비용' and '법인세' in a)

    def na(c, k):
        return sum(v[k] if t == '자산' else -v[k] if t == '부채' else 0 for (cc, _), (t, v) in bal.items() if cc == c)

    out = {}
    prev = dict(u_tot=0, dta=0, dta_up=0, u_up=0, ob=0)
    for k, d in enumerate(dates):
        uu, ud = u.get((k, s), 0), u.get((k, parent), 0)
        dta_up, dta_dn = r0(uu * tP), r0(ud * tS)
        up = uu - dta_up
        X = {'none': 0, 'pretax': ud, 'after_tax': ud - dta_dn}[pol]
        ca = r0(p * (na(s, k) - up)) + gw - X
        ob = -r0((ca - B) * r)
        dta = dta_up + dta_dn
        NI = ni(parent, k) + ni(s, k) - (uu + ud - prev['u_tot']) + (dta - prev['dta']) + (ob - prev['ob'])
        nci = r0((1 - p) * (ni(s, k) - (uu - prev['u_up']) + (dta_up - prev['dta_up'])))
        vals = {'DT.외부차이.기말': ob, 'DT.미실현재고.기말': dta, 'PL.연결순이익': NI, 'PL.비지배귀속': nci,
                'PL.지배귀속': NI - nci, 'PL.법인세비용': tax_exp(parent, k) + tax_exp(s, k) - (dta - prev['dta']) - (ob - prev['ob'])}
        for key, v in vals.items():
            out[f'{key}@{k + 1}'] = v
        prev = dict(u_tot=uu + ud, dta=dta, dta_up=dta_up, u_up=uu, ob=ob)
    return {k: out[k] for k in keys if k in out}
