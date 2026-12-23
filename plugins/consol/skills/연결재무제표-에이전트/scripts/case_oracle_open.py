# -*- coding: utf-8 -*-
"""독립 손계산(최초 연결 개시 재구성: 설립형 종속기업, 설립 후 유상증자, 공정가치 차액 없는 오래전 인수, 해외 설립형 자본 환율 이력,
일반기업회계기준 영업권 누적 상각).

엔진 모듈을 import 하지 않는다. 입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값}.
범위: 지배기업 P 와 종속기업 S 하나, 세율 0, 잔액 마감전, 12월 결산, 내부거래·배당·공정가치 차액 없음, 취득일이 첫 회계연도 시작 전(재구성).
첫 기간 전 지분변동은 국내 유상증자·추가취득만. 범위 밖이면 ValueError.

기호  p = 지배 지분율, n = 1 - p, NA = S 순자산(자본 계정 합 + 당기순이익), NA0 = 취득시 자본 합, C = 취득대가
  영업권 GW = C - p0 x NA0 (설립 출자는 0 이어야 함). 일반기업회계기준은 취득일부터 월 단위 정액 상각(회사 시트 20번째 칸 내용연수)
  첫 기간 전 이벤트(일자 t, 지분율 p0 에서 p1, 자본 증가 K, 지배기업 납입 C_e):
    손익 비율 W = 칸 입력 또는 (t - 취득일) 일수 / (첫 회계연도 시작일 - 취득일) 일수
    이벤트일 순자산 NA_e = NA0 + W x (기초 순자산 - NA0 - 이벤트 자본 증가 합) + 앞선 이벤트 자본 증가
    비지배 조정 dN = n1 x (NA_e + K) - n0 x NA_e, 자본거래 차액(대변 +) = K - C_e - dN
  비지배지분(k) = n x NA(k) x 환율, 비지배 순이익 = n x NI_S x 평균환율
  해외: 자본금 역사적 원화 = 자본금 x 취득일 환율. 이익잉여금 역사적 원화 = 자본 환율 이력 행 합(없으면 기초 이익잉여금 x 기초 환율)
    + 당기 순이익 x 평균환율. 기초 환율 = 이력 전기말 환율(없으면 첫 기간 평균환율). 환산차이(100%) = NA x 마감환율 - 역사적 원화 합.
    지배 몫 해외사업환산손익 = p x 환산차이, 기타포괄손익 = 환산차이 증감
  자본총계 = (P 자본 + P 당기순이익 - P 투자주식) + NA x 마감환율 + 영업권 잔액
  연결 이익잉여금 = 자본총계 - 비지배지분 - P 자본금 - 자본거래 차액(공시 기타자본구성요소) - 지배 몫 해외사업환산손익
  연결순이익 = NI_P + NI_S x 평균환율 - 영업권 상각
"""
import datetime as dt

PL_T = ('수익', '비용')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _months(a, b):
    """a(1일)부터 b(말일)까지 개월 수(둘 다 월 경계라고 둔다)."""
    return (b.year - a.year) * 12 + b.month - a.month + 1


def expect(spec, keys=None):
    st = spec.get('설정', {})
    if not str(st.get('잔액 기준(마감전/마감후)', '마감전')).startswith('마감전'):
        raise ValueError('마감전만')
    for sh in ('PPA', '채권채무', '수익비용', '미실현_재고', '미실현_유형자산', '소유관계', '우선주', '배당', '관계기업'):
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    gaap = str(st.get('적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)') or '').startswith('일반')
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    co = {r[0]: list(r) + [None] * (26 - len(r)) for r in spec['회사']}
    subs = [c for c, r in co.items() if str(r[2]).startswith('종속')]
    if len(subs) != 1:
        raise ValueError('종속 하나만')
    s = subs[0]
    r = co[s]
    ccy = r[3] or 'KRW'
    foreign = ccy != 'KRW'
    p_acq = float(r[5])
    inv = r[6]
    acq = _d(r[7])
    C = float(r[8])
    F0 = dt.date(dates[0].year, 1, 1)
    if acq >= F0:
        raise ValueError('재구성 사례만')
    life_y = r[19]
    bal = {}
    typ = {}
    for b in spec.get('잔액', []):
        bal[(b[0], b[1])] = [float(v or 0) for v in b[4:]]
        typ[b[1]] = b[3]

    def v(c, a, k):
        x = bal.get((c, a), [])
        return x[k] if k < len(x) else 0.0

    def ni(c, k):
        return sum(v(c, a, k) * (1 if typ[a] == '수익' else -1) for (cc, a) in bal if cc == c and typ[a] in PL_T)

    def eq(c, k):
        return sum(v(c, a, k) for (cc, a) in bal if cc == c and typ[a].startswith('자본'))

    def eq_acct(c, a, k):
        return v(c, a, k)
    eq0 = {a: float(x) for cc, a, x, *_ in spec.get('취득시 자본', []) if cc == s}
    na0 = sum(eq0.values())
    # 환율
    rates = {}
    for x in spec.get('환율', []):
        rates[int(x[1]) - 1] = (float(x[2]), float(x[3]))
    hist = [x for x in spec.get('자본환율', []) if x[0] == s]
    acq_rate = r[9]
    if foreign and acq_rate in (None, ''):
        acq_rate = next(float(x[5]) for x in hist if str(x[1]).startswith('취득'))
    acq_rate = float(acq_rate) if foreign else 1.0
    ro_h = [float(x[5]) for x in hist if str(x[1]).startswith('전기말')]
    ro = ro_h[0] if ro_h else (rates[0][1] if foreign else 1.0)
    # 첫 기간 전 이벤트
    evs = sorted((list(x) + [None] * 36 for x in spec.get('지분변동', []) if x[0] == s and _d(x[1]) < F0), key=lambda x: _d(x[1]))
    re_a = st.get('이익잉여금 계정', '이익잉여금')
    na_open_fc = eq(s, 0) + ni(s, 0) - ni(s, 0)       # 기초 = 기준일1 마감전 자본(배당 없음)
    ktot = sum(abs(float(x[7] or 0)) for x in evs if x[2] == '유상증자')
    d_tot = na_open_fc - na0 - ktot
    N = (F0 - acq).days
    p = p_acq
    cum_k = 0.0
    eqtx = 0.0
    if evs and foreign:
        raise ValueError('해외 이벤트 범위 밖')
    for x in evs:
        t = _d(x[1])
        w = float(x[9]) if x[9] not in (None, '') else (t - acq).days / N
        p0, p1 = float(x[3]), float(x[4])
        if abs(p0 - p) > 1e-9:
            raise ValueError('지분율 사슬')
        K = abs(float(x[7] or 0)) if x[2] == '유상증자' else 0.0
        if x[2] not in ('유상증자', '추가취득'):
            raise ValueError('유상증자·추가취득만')
        Ce = float(x[5] or 0)
        na_e = na0 + w * d_tot + cum_k
        dN = round((1 - p1) * (na_e + K) - (1 - p0) * na_e)
        eqtx += K - Ce - dN
        cum_k += K
        p = p1
    n = 1 - p
    gw0 = C - p_acq * na0 * acq_rate
    life_m = int(round(float(life_y) * 12)) if (gaap and life_y) else None
    out = {}
    # 해외 역사적 원화
    cap_h = sum(x * acq_rate for a, x in eq0.items() if a != re_a)
    re0_h = eq0.get(re_a, 0) * acq_rate
    if foreign:
        rows = [x for x in hist if str(x[1]).startswith('자본')]
        re_open_fc = eq_acct(s, re_a, 0)
        used = sum(float(x[4]) for x in rows if x[2] == re_a)
        re_open_h = re0_h + sum(round(float(x[4]) * float(x[5])) for x in rows if x[2] == re_a) + (re_open_fc - eq0.get(re_a, 0) - used) * ro
        cta_prev = na_open_fc * ro - cap_h - re_open_h
        out['NCI.기초@1'] = round(n * na_open_fc * ro)
    re_h = re_open_h if foreign else 0.0
    p_cap = sum(v('P', a, 0) for (cc, a) in bal if cc == 'P' and typ[a] == '자본-기타')
    for k, d in enumerate(dates):
        rc, ra = rates.get(k, (1.0, 1.0)) if foreign else (1.0, 1.0)
        ni_s = ni(s, k)
        na_fc = eq(s, k) + ni_s
        na = na_fc * rc
        am = 0.0
        am_cum = 0.0
        if life_m and gw0 > 0:
            m_open = min(_months(acq, dt.date(d.year - 1, 12, 31)), life_m)
            m_end = min(_months(acq, d), life_m)
            am = gw0 * (m_end - m_open) / life_m
            am_cum = gw0 * m_end / life_m
        gw = gw0 - am_cum
        nci = n * na
        tot = eq('P', k) + ni('P', k) - v('P', inv, k) + na + gw
        cta_par = 0.0
        if foreign:
            re_h += ni_s * ra
            cta = na - cap_h - re_h
            cta_par = p * cta
            out[f'BS.기타포괄손익누계액@{k + 1}'] = round(cta_par)
            out[f'OCI.기타포괄손익@{k + 1}'] = round(cta - cta_prev)
            cta_prev = cta
        if abs(gw) > 0.5:
            out[f'BS.영업권@{k + 1}'] = round(gw)
        out[f'BS.비지배지분@{k + 1}'] = round(nci)
        out[f'BS.자본총계@{k + 1}'] = round(tot)
        out[f'BS.이익잉여금@{k + 1}'] = round(tot - nci - p_cap - eqtx - cta_par)
        if evs:
            out[f'BS.기타자본구성요소@{k + 1}'] = round(eqtx)       # 지분거래차액 공시 줄(K-IFRS 기본)
        out[f'PL.연결순이익@{k + 1}'] = round(ni('P', k) + ni_s * ra - am)
        out[f'PL.비지배귀속@{k + 1}'] = round(n * ni_s * ra)
    if keys:
        return {x: out[x] for x in keys}
    return out
