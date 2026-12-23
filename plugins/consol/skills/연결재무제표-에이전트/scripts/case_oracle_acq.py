# -*- coding: utf-8 -*-
"""독립 손계산(사례 V3 모수 변주 기대값용): 취득·영업권·비지배지분 기본형.

엔진 모듈을 import 하지 않는다. 입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값 또는 None}.
기준일마다 취득일부터 직접 계산한다(전기 이월에 의존하지 않음).

  취득일 순자산 N0 = 취득시 자본 합 + PPA 차액 x (1 - 세율)
  영업권 = 취득대가 - 지분율 x N0 (음수면 0, 염가매수차익은 취득 회계연도 손익)
  PPA 상각누계 = 차액 x min(경과월, 내용연수) / 내용연수 (취득일이 월초, 기준일이 월말이라고 보고 월 단위)
  비지배지분 = (1 - 지분율) x (기준일 자본 + 미상각 PPA 차액 x (1 - 세율))
  연결순이익 = 회사 순이익 합 - 종속기업 배당 중 지배 수취액 - PPA 상각 x (1 - 세율) + 염가매수차익
  비지배순이익 = (1 - 지분율) x (종속 순이익 - PPA 상각 x (1 - 세율))
  연결 이익잉여금 = 지배 이익잉여금 + 지분율 x (종속 이익잉여금 - 취득일 이익잉여금 - 상각누계 x (1 - 세율)) + 인식한 염가매수차익 누계
  비지배 취득(NCI.취득) = 취득 회계연도에 (1 - 지분율) x N0
  조정분개 ENTRY.투자자본상계.<투자주식|비지배지분|영업권>, ENTRY.배당.<배당금수익 계정|비지배지분> (차변 +)
범위 밖(예외): 해외 종속, 내부거래(배당 제외), 미실현, 처분, 취득 후 종속 자본금 변동, 이월 JSON
"""
import datetime as dt

SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
OUT_OF_SCOPE = ('채권채무', '수익비용', '미실현_재고', '미실현_유형자산', 'CF내부거래', '수기조정', '연결이월')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _months(a, d):
    if d <= a:
        return 0
    m = (d.year - a.year) * 12 + d.month - a.month
    nxt = d + dt.timedelta(days=1)
    if nxt.day == 1:            # 기준일이 월말이면 그 달 포함
        m += 1
    if a.day != 1:
        raise ValueError('취득일이 월초가 아님(월할 규칙 범위 밖)')
    return m


def expect(spec, keys):
    for sh in OUT_OF_SCOPE:
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    st = spec.get('설정', {})
    post = str(st.get('잔액 기준(마감전/마감후)', '마감전')).startswith('마감후')
    re_acct = st.get('이익잉여금 계정', '미처분이익잉여금')
    parent = st.get('지배기업 회사코드', 'P')
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    sm = int(st.get('회계연도 시작월', 1) or 1)
    cos = {r[0]: r for r in spec.get('회사', [])}
    pres = st.get('표시통화', 'KRW')
    for c, r in cos.items():
        if (r[3] or pres) != pres:
            raise ValueError('해외 종속(범위 밖)')
        if c != parent and (r[10] or (len(r) > 18 and r[18])):
            raise ValueError('처분(범위 밖)')
    bal = spec.get('잔액', [])
    disc_of = {}
    for r in bal:
        disc_of[(r[0], r[1])] = r[2]

    def val(r, k):
        v = r[4 + k] if len(r) > 4 + k else None
        return float(v or 0)

    def ni(c, k):
        return sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and r[3] in ('수익', '비용'))

    def eq(c, k):
        e = sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and str(r[3]).startswith('자본'))
        return e if post else e + ni(c, k)

    def re_bal(c, k):
        e = sum(val(r, k) for r in bal if r[0] == c and r[3] == '자본-이익잉여금')
        return e if post else e + ni(c, k)

    subs = [c for c in cos if c != parent]
    acq_eq = {s: sum(float(r[2] or 0) for r in spec.get('취득시 자본', []) if r[0] == s) for s in subs}
    acq_re = {s: sum(float(r[2] or 0) for r in spec.get('취득시 자본', []) if r[0] == s and r[1] == re_acct) for s in subs}
    acq_other = {s: acq_eq[s] - acq_re[s] for s in subs}
    divs = spec.get('배당', [])
    out = {}
    for key in keys:
        name, _, n = key.rpartition('@')
        k = int(n) - 1
        if k >= len(dates):
            out[key] = None
            continue
        d = dates[k]
        F = dt.date(d.year if d.month >= sm else d.year - 1, sm, 1)
        prev_end = F - dt.timedelta(days=1)
        disc = {}
        for r in bal:
            if r[3] in ('자산', '부채'):
                disc[(r[3], r[2])] = disc.get((r[3], r[2]), 0) + val(r, k)
        gw = bargain_k = bargain_cum = nci_acq = 0.0
        ent = {}      # 조정분개 키(종류.계정) -> 순액(차변 +)
        nci = nci_ni = adj_ni = re_adj = dtl = 0.0
        pl = {}
        for r in bal:
            if r[0] in cos and r[3] in ('수익', '비용'):
                pl[r[2]] = pl.get(r[2], 0) + val(r, k)
        for s in subs:
            cr = cos[s]
            a = _d(cr[7])
            if a is None or a > d:
                continue
            share = float(cr[5])
            tax = float(cr[4] or 0)
            price = float(cr[8] or 0)
            ppa = [r for r in spec.get('PPA', []) if r[0] == s]
            n0 = acq_eq[s]
            rem = cum_pre = cum = 0.0
            for p in ppa:
                t = float(p[8]) if p[8] not in (None, '') else tax
                f = float(p[3])
                n0 += f * (1 - t)
                if str(p[4]).startswith('상각'):
                    L = float(p[5])
                    c1 = f * min(_months(a, d), L) / L
                    c0 = f * min(_months(a, prev_end), L) / L if prev_end >= a else 0.0
                else:
                    c1 = c0 = 0.0
                if c1 - c0:
                    dd = disc_of.get((s, p[7]), p[7])
                    pl[dd] = pl.get(dd, 0) + (c1 - c0)
                    pl['법인세비용'] = pl.get('법인세비용', 0) - (c1 - c0) * t
                rem += (f - c1) * (1 - t)
                cum += c1 * (1 - t)
                cum_pre += c0 * (1 - t)
                dtl += (f - c1) * t
                acct_disc = disc_of.get((s, p[2])) or p[2]
                key_ = ('자산', acct_disc) if f >= 0 else ('부채', acct_disc)
                disc[key_] = disc.get(key_, 0) + abs(f - c1)
            g = price - share * n0
            if a >= F:
                nci_acq += (1 - share) * n0
            for ek, ev in ((f'투자자본상계.{cr[6]}', -price), ('투자자본상계.비지배지분', -(1 - share) * n0),
                           (f'투자자본상계.{st.get("영업권 계정", "영업권")}', max(g, 0.0))):
                ent[ek] = ent.get(ek, 0.0) + ev
            if g >= 0:
                gw += g
            else:
                bargain_cum += -g
                if a >= F:
                    bargain_k += -g
            other_now = eq(s, k) - re_bal(s, k)
            if abs(other_now - acq_other[s]) > 0.5:
                raise ValueError('취득 후 종속 자본금 등 변동(범위 밖)')
            amort_k = cum - cum_pre
            nci += (1 - share) * (eq(s, k) + rem)
            nci_ni += (1 - share) * (ni(s, k) - amort_k)
            adj_ni += -amort_k
            re_adj += share * (re_bal(s, k) - acq_re[s] - cum)
            inv = cr[6]
            disc[('자산', disc_of.get((parent, inv), inv))] = disc.get(('자산', disc_of.get((parent, inv), inv)), 0) - price
        div_p = sum(float(r[4] or 0) for r in divs if int(r[0]) == k + 1 and r[1] in subs and r[2] == parent)
        for r in divs:
            if int(r[0]) == k + 1 and r[1] in subs and r[2] == parent:
                ent[f'배당.{r[5]}'] = ent.get(f'배당.{r[5]}', 0.0) + float(r[4] or 0)
                ent['배당.비지배지분'] = ent.get('배당.비지배지분', 0.0) + float(r[3] or 0) - float(r[4] or 0)
        for r in divs:
            if int(r[0]) == k + 1 and r[1] in subs and r[2] == parent and r[4]:
                dd = disc_of.get((parent, r[5]), r[5])
                pl[dd] = pl.get(dd, 0) - float(r[4])
        c_ni = sum(ni(c, k) for c in cos) - div_p + adj_ni + bargain_k
        if gw:
            disc[('자산', st.get('영업권 계정', '영업권'))] = disc.get(('자산', st.get('영업권 계정', '영업권')), 0) + gw
        if dtl:
            disc[('부채', '이연법인세부채')] = disc.get(('부채', '이연법인세부채'), 0) + dtl
        p_eq = {}
        for r in bal:
            if r[0] == parent and str(r[3]).startswith('자본'):
                p_eq[r[2]] = p_eq.get(r[2], 0) + val(r, k)
        re_disc = disc_of.get((parent, re_acct), '이익잉여금')
        p_eq[re_disc] = re_bal(parent, k) + re_adj + bargain_cum
        assets = sum(v for (sec, _), v in disc.items() if sec == '자산')
        liabs = sum(v for (sec, _), v in disc.items() if sec == '부채')
        head, _, rest = name.partition('.')
        v = None
        if name == 'BS.영업권':
            v = gw
        elif name in ('BS.비지배지분', 'NCI.기말'):
            v = nci
        elif name == 'BS.자산총계':
            v = assets
        elif name == 'BS.부채총계':
            v = liabs
        elif name == 'BS.자본총계':
            v = assets - liabs
        elif name == 'PL.연결순이익':
            v = c_ni
        elif name in ('PL.비지배귀속', 'NCI.순이익'):
            v = nci_ni
        elif name == 'PL.지배귀속':
            v = c_ni - nci_ni
        elif name == 'NCI.배당':
            v = -sum((1 - float(cos[r[1]][5])) * float(r[3] or 0) for r in divs if int(r[0]) == k + 1 and r[1] in subs)
        elif head == 'ENTRY' and ':' not in rest and rest in ent:
            v = ent[rest]
        elif name == 'NCI.취득':
            v = nci_acq
        elif name == 'DT.PPA.기말':
            v = -dtl
        elif name == 'PL.염가매수차익':
            v = bargain_k
        elif head == 'BS':
            if rest in p_eq:
                v = p_eq[rest]
            elif ('자산', rest) in disc or ('부채', rest) in disc:
                v = disc.get(('자산', rest), 0) + disc.get(('부채', rest), 0)
        elif head == 'PL' and rest in pl:
            v = pl[rest]
        elif head == 'CE' and rest.endswith('_기말') and rest[:-3] in p_eq:
            v = p_eq[rest[:-3]]
        out[key] = None if v is None else round(v)
    return out
