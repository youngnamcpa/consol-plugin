# -*- coding: utf-8 -*-
"""독립 손계산(사례 V3 모수 변주 기대값용): 해외종속 환산 기본형. 엔진 모듈을 import 하지 않는다.

종속 1개 이상(기능통화 외화 또는 원화), 취득일이 첫 기준일의 회계연도 안, 기준일을 순서대로 굴린다.
  외화 순자산(조정) E_k = 기준일 자본 + 미상각 PPA 차액 x (1 - 세율)
  역사적 원화 H_k = 취득일 N0 x 취득일 환율 + 합(기간 조정순이익 x 기간 평균환율)
  환산차이 누계 CTA_k = E_k x 기말환율 - H_k      (비지배 몫 (1 - 지분율))
  영업권(외화) = 취득대가 / 취득일 환율 - 지분율 x N0, 원화 = 외화 x 기말환율, 영업권 환산차이(지배 100%) = 외화 x (기말 - 취득일 환율)
  연결순이익 = 지배 순이익 + 합(조정순이익 x 평균환율),  비지배순이익 = (1 - 지분율) x 조정순이익 x 평균환율
  기타포괄손익(당기) = CTA·영업권 환산차이 증감,  비지배 몫 = (1 - 지분율) x CTA 증감
범위 밖(예외): 내부거래·배당·미실현·처분·이월 JSON, 취득 후 종속 자본금 변동, 첫 기준일 회계연도 전 취득, 염가매수
"""
import datetime as dt

SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
OUT = ('채권채무', '수익비용', '미실현_재고', '미실현_유형자산', '배당', 'CF내부거래', '수기조정', '연결이월')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _months(a, d):
    if d <= a:
        return 0
    if a.day != 1:
        raise ValueError('취득일이 월초가 아님')
    m = (d.year - a.year) * 12 + d.month - a.month
    return m + 1 if (d + dt.timedelta(days=1)).day == 1 else m


def expect(spec, keys):
    for sh in OUT:
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    st = spec.get('설정', {})
    post = str(st.get('잔액 기준(마감전/마감후)', '마감전')).startswith('마감후')
    parent = st.get('지배기업 회사코드', 'P')
    pres = st.get('표시통화', 'KRW')
    sm = int(st.get('회계연도 시작월', 1) or 1)
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    re_acct = st.get('이익잉여금 계정', '미처분이익잉여금')
    cos = {r[0]: r for r in spec.get('회사', [])}
    bal = spec.get('잔액', [])
    disc_of = {(r[0], r[1]): r[2] for r in bal}
    rates = {}
    for r in spec.get('환율', []):
        rates[(r[0], int(r[1]), r[4] or None)] = (float(r[2] or 0), float(r[3] or 0))

    def rate(c, k, i):
        cur = cos[c][3] or pres
        if cur == pres:
            return 1.0
        v = rates.get((cur, k + 1, c)) or rates.get((cur, k + 1, None))
        if not v or not v[i]:
            raise ValueError('환율 없음')
        return v[i]

    def val(r, k):
        return float((r[4 + k] if len(r) > 4 + k else 0) or 0)

    def ni(c, k):
        return sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and r[3] in ('수익', '비용'))

    def eq(c, k):
        e = sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and str(r[3]).startswith('자본'))
        return e if post else e + ni(c, k)

    def re_bal(c, k):
        e = sum(val(r, k) for r in bal if r[0] == c and r[3] == '자본-이익잉여금')
        return e if post else e + ni(c, k)

    subs = [c for c in cos if c != parent]
    F0 = dt.date(dates[0].year if dates[0].month >= sm else dates[0].year - 1, sm, 1)
    per = {}   # (s, k) -> dict
    for s in subs:
        cr = cos[s]
        if cr[10] or (len(cr) > 18 and cr[18]):
            raise ValueError('처분(범위 밖)')
        a = _d(cr[7])
        if a < F0:
            raise ValueError('첫 회계연도 전 취득(범위 밖)')
        share, tax, price = float(cr[5]), float(cr[4] or 0), float(cr[8] or 0)
        ra_acq = float(cr[9]) if (cr[3] or pres) != pres else 1.0
        acq_eq = sum(float(r[2] or 0) for r in spec.get('취득시 자본', []) if r[0] == s)
        acq_re = sum(float(r[2] or 0) for r in spec.get('취득시 자본', []) if r[0] == s and r[1] == re_acct)
        ppa = [r for r in spec.get('PPA', []) if r[0] == s]
        n0 = acq_eq + sum(float(p[3]) * (1 - (float(p[8]) if p[8] not in (None, '') else tax)) for p in ppa)
        gw_fc = price / ra_acq - share * n0
        if gw_fc < -0.005:
            raise ValueError('염가매수(범위 밖)')
        hist = n0 * ra_acq
        prev_cum = 0.0
        prev = dict(cta=0.0, gwcta=0.0)
        for k, d in enumerate(dates):
            if a > d:
                raise ValueError('기준일 뒤 취득(범위 밖)')
            if abs((eq(s, k) - re_bal(s, k)) - (acq_eq - acq_re)) > 0.005:
                raise ValueError('취득 후 자본금 변동(범위 밖)')
            rem = cum = amort_pre = 0.0
            for p in ppa:
                t = float(p[8]) if p[8] not in (None, '') else tax
                f = float(p[3])
                c1 = f * min(_months(a, d), float(p[5])) / float(p[5]) if str(p[4]).startswith('상각') else 0.0
                rem += (f - c1) * (1 - t)
                cum += c1 * (1 - t)
                amort_pre += c1
            amort_k = cum - prev_cum
            prev_cum = cum
            ra_k, rc_k = rate(s, k, 1), rate(s, k, 0)
            ni_adj = ni(s, k) - amort_k
            hist += ni_adj * ra_k
            E = eq(s, k) + rem
            cta = E * rc_k - hist
            gwcta = gw_fc * (rc_k - ra_acq)
            per[(s, k)] = dict(share=share, E=E, rc=rc_k, ra=ra_k, ni_adj=ni_adj, cta=cta, d_cta=cta - prev['cta'],
                               gw=gw_fc * rc_k, gwcta=gwcta, d_gwcta=gwcta - prev['gwcta'], rem_fc=[(p, rem) for p in ppa],
                               ppa_rem={p[2]: float(p[3]) - (float(p[3]) * min(_months(a, d), float(p[5])) / float(p[5])
                                                             if str(p[4]).startswith('상각') else 0.0) for p in ppa},
                               post_re=None, price=price, inv=cr[6], dtl=sum(
                                   (float(p[3]) - (float(p[3]) * min(_months(a, d), float(p[5])) / float(p[5])
                                                   if str(p[4]).startswith('상각') else 0.0)) *
                                   (float(p[8]) if p[8] not in (None, '') else tax) for p in ppa) * rc_k)
            per[(s, k)]['re_post'] = (per.get((s, k - 1), {}).get('re_post', 0.0)) + ni_adj * ra_k
            prev = per[(s, k)]
    out = {}
    for key in keys:
        name, _, n = key.rpartition('@')
        k = int(n) - 1
        if k >= len(dates):
            out[key] = None
            continue
        disc = {}
        for r in bal:
            if r[3] in ('자산', '부채'):
                disc[(r[3], r[2])] = disc.get((r[3], r[2]), 0) + val(r, k) * rate(r[0], k, 0)
        p_eq = {}
        for r in bal:
            if r[0] == parent and str(r[3]).startswith('자본'):
                p_eq[r[2]] = p_eq.get(r[2], 0) + val(r, k)
        re_disc = disc_of.get((parent, re_acct), '이익잉여금')
        p_eq[re_disc] = re_bal(parent, k)
        c_ni = ni(parent, k)
        nci = nci_ni = oci = oci_nci = 0.0
        gw = 0.0
        own_oci_cum = 0.0
        for s in subs:
            x = per[(s, k)]
            sh = x['share']
            for acct, f_rem in x['ppa_rem'].items():
                dd = disc_of.get((s, acct), acct)
                disc[('자산', dd)] = disc.get(('자산', dd), 0) + f_rem * x['rc']
            if x['dtl']:
                disc[('부채', '이연법인세부채')] = disc.get(('부채', '이연법인세부채'), 0) + x['dtl']
            inv_d = disc_of.get((parent, x['inv']), x['inv'])
            disc[('자산', inv_d)] = disc.get(('자산', inv_d), 0) - x['price']
            gw += x['gw']
            c_ni += x['ni_adj'] * x['ra']
            nci_ni += (1 - sh) * x['ni_adj'] * x['ra']
            nci += (1 - sh) * x['E'] * x['rc']
            oci += x['d_cta'] + x['d_gwcta']
            oci_nci += (1 - sh) * x['d_cta']
            own_oci_cum += sh * x['cta'] + x['gwcta']
            p_eq[re_disc] += sh * x['re_post']
        if gw:
            disc[('자산', st.get('영업권 계정', '영업권'))] = disc.get(('자산', st.get('영업권 계정', '영업권')), 0) + gw
        cta_disc = '기타포괄손익누계액'
        p_eq[cta_disc] = p_eq.get(cta_disc, 0) + own_oci_cum
        assets = sum(v for (sec, _), v in disc.items() if sec == '자산')
        liabs = sum(v for (sec, _), v in disc.items() if sec == '부채')
        head, _, rest = name.partition('.')
        v = {'BS.영업권': gw, 'BS.비지배지분': nci, 'NCI.기말': nci, 'BS.자산총계': assets, 'BS.부채총계': liabs,
             'BS.자본총계': assets - liabs, 'PL.연결순이익': c_ni, 'PL.비지배귀속': nci_ni, 'NCI.순이익': nci_ni,
             'PL.지배귀속': c_ni - nci_ni, 'OCI.기타포괄손익': oci, 'OCI.비지배귀속': oci_nci, 'NCI.기타포괄': oci_nci,
             'OCI.지배귀속': oci - oci_nci, 'OCI.총포괄손익': c_ni + oci}.get(name)
        if v is None and head == 'BS':
            if rest in p_eq:
                v = p_eq[rest]
            elif ('자산', rest) in disc or ('부채', rest) in disc:
                v = disc.get(('자산', rest), 0) + disc.get(('부채', rest), 0)
        out[key] = None if v is None else round(v)
    return out
