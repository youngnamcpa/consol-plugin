# -*- coding: utf-8 -*-
"""합성 사례 정답 (엔진과 독립된 손계산). 엔진 모듈을 import 하지 않는다.

시나리오 상수는 build_case.py 와 같은 값을 여기 다시 적는다(의도적 중복).
주요 합계를 공식으로 직접 계산해 정답.json 으로 낸다. 대조는 대조.py.

usage: python 정답_손계산.py <out 정답.json>
"""
import json
import sys

M = 1_000_000


def calc():
    out = {}
    # ---------------- 공통 상수
    p1, n1, t1 = 0.8, 0.2, 0.22          # S1
    p2, n2, t2 = 0.6, 0.4, 0.21          # S2
    tp = 0.22                            # P (매입회사 P 세율)
    r_acq, r_c = 1300, {2025: 1400, 2026: 1450}
    r_a = {2025: 1350, 2026: 1420}
    ob_rate = 0.10
    cons_s2 = 1505.4 * M
    # S1 취득: 자본 800, PPA 토지 100 + 건물 60(120개월), 세율 22%
    s1_na_acq = 800 * M
    s1_fvd = 160 * M
    s1_dtl_acq = s1_fvd * t1
    s1_fv_net = s1_na_acq + s1_fvd - s1_dtl_acq
    s1_nci_acq = n1 * s1_fv_net
    s1_gw = 1000 * M - p1 * s1_fv_net
    # S2 취득 (USD): 자본 1,500,000, PPA 300,000(60개월), 세율 21%
    s2_na_acq = 1_500_000
    s2_fvd = 300_000
    s2_fv_net = s2_na_acq + s2_fvd - s2_fvd * t2
    s2_nci_acq = n2 * s2_fv_net * r_acq
    s2_gw_fc = cons_s2 / r_acq - p2 * s2_fv_net
    # 회사별 숫자
    P = {2025: dict(ni=1170 * M, assets=8670 * M, liab=2700 * M, cash=664.6 * M, re_pre=1800 * M, cap=3000 * M, div_ext=200 * M),
         2026: dict(ni=1413 * M, assets=(1177.6 + 2300 + 100 + 1700 + 2100 + 2505.4) * M, liab=2800 * M, cash=1177.6 * M, re_pre=2670 * M,
                    cap=3000 * M, div_ext=300 * M)}
    S1 = {2025: dict(ni=343.2 * M, assets=1800 * M, liab=656.8 * M, cash=300 * M, re_pre=300 * M),
          2026: dict(ni=346.32 * M, assets=2150 * M, liab=710.48 * M, cash=400 * M, re_pre=593.2 * M)}
    S2 = {2025: dict(ni=158_000, assets=2_548_000, liab=890_000, cash=450_000, re_pre=500_000, div=0),
          2026: dict(ni=316_000, assets=2_860_000, liab=936_000, cash=600_000, re_pre=608_000, div=50_000)}
    ic_bs = {2025: 190 * M, 2026: (60 + 100 + 174) * M}
    u_down = {2024: 0, 2025: 80 * M * 0.25, 2026: 120 * M * 0.25}     # 매입 S1 세율 22%
    u_up = {2024: 0, 2025: 100 * M * 0.20, 2026: 60 * M * 0.20}       # 매입 P 세율 22%
    G = 40 * M
    ppe_cum = {2024: 0, 2025: 6, 2026: 18}
    s1_amort_m = {2025: 12, 2026: 12}
    s2_amort_m = {2025: 6, 2026: 12}
    div_s1, div_s1_p = {2025: 0, 2026: 50 * M}, {2025: 0, 2026: 40 * M}
    div_s2_krw = {2025: 0, 2026: 50_000 * r_a[2026]}
    # S2 역사적 환산 이익잉여금(마감전)
    s2_re_hist = {2025: 500_000 * r_acq, 2026: 500_000 * r_acq + 158_000 * r_a[2025] - 50_000 * r_a[2026]}
    cum_cta_ob = 0
    prev = dict(nci=0, re_post=2000 * M, oci_own=0, cash=2270 * M)
    s2_cum_amort_fc = 0
    for y in (2025, 2026):
        rc, ra = r_c[y], r_a[y]
        # ---- PPA
        s1_am = s1_fvd * 0 + 60 * M * s1_amort_m[y] / 120
        s1_am_tax = s1_am * t1
        s1_cum_am = 60 * M * sum(s1_amort_m[x] for x in s1_amort_m if x <= y) / 120
        s2_am_fc = s2_fvd * s2_amort_m[y] / 60
        s2_cum_amort_fc += s2_am_fc
        s2_am = s2_am_fc * ra
        s2_am_tax = s2_am_fc * t2 * ra
        # ---- 미실현
        d_down = u_down[y] - u_down[y - 1]
        d_up = u_up[y] - u_up[y - 1]
        ppe_u = {x: (G - G * ppe_cum[x] / 60 if x >= 2025 else 0) for x in ppe_cum}   # 2025-07-01 거래 전에는 0
        ppe_eff = (-G if y == 2025 else 0) + G * (ppe_cum[y] - ppe_cum[y - 1]) / 60 + (ppe_u[y] - ppe_u[y - 1]) * tp
        inv_eff = -(d_down + d_up) + (d_down * t1 + d_up * tp)
        up_eff = -d_up * (1 - tp) + ppe_eff          # S1 상향 효과(세후)
        # ---- S2 환산
        s2 = S2[y]
        s2_na = (s2['assets'] - s2['liab']) * rc
        s2_ni = s2['ni'] * ra
        s2_cta = s2_na - 1_000_000 * r_acq - s2_re_hist[y] - s2_ni        # 누적 환산차이(이익 +)
        s2_fvd_net_now = (s2_fvd - s2_cum_amort_fc) * (1 - t2) * rc
        s2_gw_now = s2_gw_fc * rc
        # ---- 외부차이 (S2)
        ca = p2 * (s2_na + s2_fvd_net_now) + s2_gw_now
        ob = ob_rate * (ca - cons_s2)
        hist_fvd_net = s2_fvd * (1 - t2) * r_acq - sum(
            (s2_fvd * m_ / 60) * (1 - t2) * r_a[x] for x, m_ in s2_amort_m.items() if x <= y)
        cta_parent_pre = p2 * s2_cta + (s2_gw_now - s2_gw_fc * r_acq) + p2 * (s2_fvd_net_now - hist_fvd_net)
        if y == 2025:
            oci_parent_cur = cta_parent_pre
        else:
            oci_parent_cur = cta_parent_pre - prev['cta_parent_pre']
        ob_oci = ob_rate * oci_parent_cur
        ob_pl = (ob - prev.get('ob', 0)) - ob_oci
        cum_cta_ob += ob_oci
        # ---- 순이익
        div_elim = -(div_s1_p[y] + p2 * div_s2_krw[y])
        ni = (P[y]['ni'] + S1[y]['ni'] + s2_ni + inv_eff + ppe_eff - s1_am + s1_am_tax - s2_am + s2_am_tax - ob_pl + div_elim)
        nci_ni = n1 * (S1[y]['ni'] - s1_am + s1_am_tax + up_eff) + n2 * (s2_ni - s2_am + s2_am_tax)
        # ---- 비지배지분 (비례지분: 순자산 + FV차액 순액 - 상향 미실현 순액)
        s1_na = S1[y]['assets'] - S1[y]['liab']
        s1_fvd_net = (s1_fvd - s1_cum_am) * (1 - t1)
        up_bal = u_up[y] * (1 - tp) + ppe_u[y] * (1 - tp)
        nci = n1 * (s1_na + s1_fvd_net - up_bal) + n2 * (s2_na + s2_fvd_net_now)
        # ---- 자산·부채
        assets = (P[y]['assets'] + S1[y]['assets'] + s2['assets'] * rc - ic_bs[y] - 2505.4 * M - u_down[y] - u_up[y] - ppe_u[y]
                  + (s1_fvd - s1_cum_am) + (s2_fvd - s2_cum_amort_fc) * rc + s1_gw + s2_gw_now
                  + (u_down[y] * t1 + u_up[y] * tp + ppe_u[y] * tp))
        liab = (P[y]['liab'] + S1[y]['liab'] + s2['liab'] * rc - ic_bs[y] + (s1_fvd - s1_cum_am) * t1
                + (s2_fvd - s2_cum_amort_fc) * t2 * rc + ob)
        equity = assets - liab
        cta_parent = cta_parent_pre - cum_cta_ob
        own_ni = ni - nci_ni
        re_post = prev['re_post'] + own_ni - P[y]['div_ext']
        nci_oci = n2 * (s2_cta - prev.get('s2_cta', 0)) + n2 * ((s2_fvd_net_now - hist_fvd_net) - prev.get('fvd_cta', 0))
        oci_own = cta_parent - prev['oci_own']
        # ---- 현금흐름
        cash = P[y]['cash'] + S1[y]['cash'] + s2['cash'] * rc
        s2_open_cash = 400_000 * r_acq if y == 2025 else 450_000 * r_c[2025]
        s2_flows = (50_000 * ra) if y == 2025 else (150_000 * ra)
        fx = s2['cash'] * rc - s2_open_cash - s2_flows
        out[str(y)] = dict(
            순이익=ni, 비지배순이익=nci_ni, 지배순이익=own_ni, 자산총계=assets, 부채총계=liab, 자본총계=equity, 비지배지분=nci,
            이익잉여금=re_post, 해외사업환산손익=cta_parent, 기타포괄손익_지배=oci_own, 기타포괄손익_비지배=nci_oci,
            총포괄손익=ni + oci_own + nci_oci, 영업권=s1_gw + s2_gw_now, 외부차이이연법인세=ob, 기말현금=cash, 환율변동효과=fx,
            현금순증감=cash - prev['cash'] - fx,
            # 줄 단위: 종속취득대가 태그 줄은 연결범위 재분류 후 0, 순현금 줄 = -(S1 대가 + S2 대가) + 취득 현금(S1 기초현금 + S2 기초현금 x 취득일 환율)
            CF_종속취득대가줄=0 if y == 2025 else 0,
            CF_종속취득순현금=(-(1000 * M + cons_s2) + 100 * M + 400_000 * r_acq) if y == 2025 else 0)
        prev.update(nci=nci, re_post=re_post, oci_own=cta_parent, cash=cash, ob=ob, cta_parent_pre=cta_parent_pre, s2_cta=s2_cta,
                    fvd_cta=s2_fvd_net_now - hist_fvd_net)
    # 독립 항등식: 자본총계 = 자본금 + 이익잉여금 + 환산손익 + 비지배지분
    for y in ('2025', '2026'):
        o = out[y]
        o['자본항등식차이'] = o['자본총계'] - (3000 * M + o['이익잉여금'] + o['해외사업환산손익'] + o['비지배지분'])
    _ = (s1_nci_acq, s2_nci_acq)
    return out


if __name__ == '__main__':
    res = calc()
    res = {y: {k: round(v) for k, v in d.items()} for y, d in res.items()}
    with open(sys.argv[1], 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    for y, d in res.items():
        print(y, d)
