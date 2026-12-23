# -*- coding: utf-8 -*-
"""지배력 유지 지분변동 이벤트(consol_events, U12·U13) 손계산 대조.

정답은 이 파일의 손계산 식(엔진 import 없음). 금액 단위 M = 1,000,000 원.
기본 자료(_case_events): S 취득일 2024-01-01 순자산 300, 2024 순이익 50(2024 말 순자산 350), 2025 순이익 40(2025 말 390).

  A K-IFRS 추가취득 2025-01-01  60% 에서 80%, 대가 90: dNCI = 0.2 x 350 = -70, 차액 90 - 70 = 20(자본 차감)
  B K-IFRS 일부처분 2025-01-01  80% 에서 60%, 대가 100: dNCI = +70, 차액 30(자본 가산), 영업권 60 불변, 별도 처분이익 25 제거
  C 일반기준 일부처분(같은 자료, 정책 선택값 pro_rata): 영업권 60 x d/p(0.25) = 15 제거, 연결자본잉여금 100 - 70 - 15 = 15
  D 일반기준 일부처분 2025-07-01, 영업권 5년 상각: 상각 1~6월 6, 이벤트일 잔액 42 의 0.25 = 10.5 제거, 7~12월 4.5
     D2 같은 거래 해외종속: 영업권 기능통화 잔액 27천 USD 를 기말환율로
  E K-IFRS 불균등 유상증자 100(지배 60, 외부 40) 60% 에서 65%: dNCI = 0.35 x 450 - 0.4 x 350 = 17.5, 차액 22.5 가산
     현금흐름: 지배 납입 60 내부 제거, 외부 납입 40 재무활동 유입
  F K-IFRS 자기주식 취득 50(외부 주주에게서) 60% 에서 2/3: dNCI = 1/3 x 300 - 0.4 x 350 = -40, 차액 10 차감
  G K-IFRS 해외종속(USD) 추가취득 2025-01-01: 환산차이 누계 32.5 의 0.2 = 6.5 를 지배 OCI 로 재귀속
  H K-IFRS 기중 추가취득 2025-07-01: 일할 w = 181/365, 입력 비율 w = 0.25
  I 일반기준 2개년: 2024-07-01 일부처분(이익, 연결자본잉여금) 뒤 2025-01-01 추가취득(손실, 잉여금 소진 후 연결자본조정)
     2025 단독 실행(이월 JSON) = 2개년 실행
  J V26: 이벤트 없는 지분율 변동(지분율(전) 불일치), 이월 지분율 불일치는 FAIL
"""
import datetime as dt
import glob
import json
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import M, tmpdir, run_engine, fails, Check  # noqa: E402
import _case_events as CE  # noqa: E402
from _case_small import render_gate  # noqa: E402

D = dt.date
G = '일반기업회계기준'
ACC_I = '지분거래차액'
SURP, ADJ = '연결자본잉여금(지분거래)', '연결자본조정(지분거래)'
PRO = {'goodwill_on_partial_disposal': 'pro_rata'}   # C, D, I: 일반기준 선택값(처분비율 제거). 기본값 nci_transfer 는 test_kgaap_partial_goodwill.py


def half_up(x):
    import math
    return int(math.floor(abs(x) + 0.5)) * (1 if x >= 0 else -1)


def run(td, name, spec):
    inp = os.path.join(td, name, 'in')
    CE.build(inp, spec)
    return run_engine(inp, os.path.join(td, name, 'w')) + (os.path.join(td, name, 'w'),)


def last(R):
    return R['periods'][-1]


def rows_of(rows, code):
    return [r for r in rows if r['code'] == code]


def cf_line(P, item):
    return sum(ln['cons'] for ln in P['cf']['lines'] if ln['item'] == item)


def main():
    ck = Check('지배력 유지 지분변동(추가취득·일부처분·증자·자기주식·해외·안분·이월)')
    with tmpdir() as td:
        # ---------------------------------------------------------------- A 추가취득
        R, rows, code, _ = run(td, 'A', dict(p=0.6, cost=250 * M, p_inv={2: 90 * M},
                                            events=[('S', D(2025, 1, 1), '추가취득', 0.6, 0.8, 90 * M, 'Y')]))
        P = last(R)
        ck.true('A verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('A 자본거래 차액(차변 20)', P['cons'].get(ACC_I), (90 - 0.2 * 350) * M)
        ck.eq('A 비지배지분 기말 = 0.2 x 390', P['fs']['nci']['close'], 0.2 * 390 * M)
        ck.eq('A 비지배지분 지분변동 = -0.2 x 350', P['fs']['nci'].get('eqtx'), -0.2 * 350 * M)
        ck.eq('A 비지배 순이익 = 0.2 x 40', P['fs']['nci_ni'], 0.2 * 40 * M)
        ck.eq('A 영업권 불변 250 - 0.6 x 300', P['cons'].get('영업권'), (250 - 0.6 * 300) * M)
        ck.eq('A 투자주식 상계 후 0', P['cons'].get(CE.INV, 0), 0)
        ck.eq('A 재무활동 비지배지분 거래 -90', cf_line(P, '종속기업 지분 거래(지배력 유지)'), -90 * M)
        ck.eq('A 투자활동 지분거래 줄 0', cf_line(P, '종속기업투자 지분 거래'), 0)
        ck.eq('A 자본변동표 지분변동 줄 자본거래 차액', P['fs']['ce']['mv']['eqtx'].get('기타자본구성요소'), -(90 - 70) * M)
        ck.true('A V18·V20·V26 실행', all(rows_of(rows, c) for c in ('V18', 'V20', 'V26')))
        ck.true('A 이월 JSON 지분율·차액 누계', _carry_has(os.path.join(td, 'A', 'w'), 'S', 0.8, {ACC_I: -20 * M}))

        # ---------------------------------------------------------------- B, C 일부처분(K-IFRS, 일반기준)
        base = dict(p=0.8, cost=300 * M, p_inv={2: -75 * M}, p_gain={2: 25 * M},
                    events=[('S', D(2025, 1, 1), '일부처분', 0.8, 0.6, 100 * M, 'Y', None, None, None, None, CE.GAIN),
                            ('S', D(2025, 3, 1), '단계취득', 0.6, 0.6, 0, 'Y')])
        R, rows, code, _ = run(td, 'B', base)
        P = last(R)
        ck.true('B verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('B 자본거래 차액(대변 30)', P['cons'].get(ACC_I), -(100 - 0.2 * 350) * M)
        ck.eq('B 영업권 불변 60', P['cons'].get('영업권'), 60 * M)
        ck.eq('B 비지배지분 = 0.4 x 390', P['fs']['nci']['close'], 0.4 * 390 * M)
        ck.eq('B 연결 순이익 = 40 + 40(별도 처분이익 제거)', P['fs']['ni'], 80 * M)
        ck.eq('B 비지배 순이익 0.4 x 40', P['fs']['nci_ni'], 16 * M)
        ck.eq('B 재무활동 +100', cf_line(P, '종속기업 지분 거래(지배력 유지)'), 100 * M)
        ck.true('B 단계취득 행 REVIEW', any(r['result'] == 'REVIEW' and '범위 밖' in r['name'] for r in rows))
        R, rows, code, _ = run(td, 'C', dict(base, std=G, policy=PRO))
        P = last(R)
        ck.true('C verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('C 영업권 60 x (1 - 0.25)', P['cons'].get('영업권'), 45 * M)
        ck.eq('C 연결자본잉여금 100 - 70 - 15', P['cons'].get(SURP), -15 * M)
        ck.eq('C 연결자본조정 0', P['cons'].get(ADJ, 0), 0)
        ck.eq('C 비지배지분 0.4 x 390', P['fs']['nci']['close'], 0.4 * 390 * M)
        ck.true('C 고정 양식 자본잉여금에 차액', _form_cap(P, '자본잉여금') is not None)

        # ---------------------------------------------------------------- D 일반기준 기중 일부처분, 영업권 상각 분할
        w = (D(2025, 7, 1) - D(2025, 1, 1)).days / 365
        na_e = (350 + 40 * w) * M
        dnci = half_up(0.4 * na_e - 0.2 * na_e)
        R, rows, code, wdir = run(td, 'D', dict(base, std=G, policy=PRO, gw_life=5,
                                            events=[('S', D(2025, 7, 1), '일부처분', 0.8, 0.6, 100 * M, 'Y', None, None, None, None, CE.GAIN)]))
        P = last(R)
        ck.true('D verify exit 0', code == 0, str(fails(rows)[:3]))
        g = P['info']['S']['gw']
        ck.eq('D 영업권 상각 2025 = 6 + 4.5', g['amort'], 10.5 * M)
        ck.eq('D 영업권 제거 = 42 x 0.25', g.get('eqtx'), 10.5 * M)
        ck.eq('D 영업권 기말 = 0.75 x (60 - 24)', P['cons'].get('영업권'), 27 * M)
        ck.eq('D 비지배 조정 = 0.2 x NA_e(일할)', P['fs']['nci'].get('eqtx'), dnci, tol=1)
        ck.eq('D 연결자본잉여금 = 100 - dNCI - 10.5', P['cons'].get(SURP), -(100 * M - dnci - 10.5 * M), tol=1)
        ck.eq('D 비지배 순이익 = (0.2w + 0.4(1-w)) x 40', P['fs']['nci_ni'], half_up((0.2 * w + 0.4 * (1 - w)) * 40 * M), tol=1)
        ck.eq('D 비지배지분 기말 0.4 x 390', P['fs']['nci']['close'], 0.4 * 390 * M, tol=2)
        ck.true('D V17 PASS', rows_of(rows, 'V17') and all(r['result'] == 'PASS' for r in rows_of(rows, 'V17')))
        ck.true('D 렌더 게이트', _render_ok(wdir, os.path.join(td, 'D.xlsx')))
        # D-2 해외종속(USD) 같은 거래: 영업권 기능통화 60천 x 0.75 x (1 - 24/60) = 27천, 기말환율 1,200
        R, rows, code, _ = run(td, 'D2', dict(base, std=G, policy=PRO, gw_life=5, usd={'acq': 1000, 1: (1100, 1050), 2: (1200, 1150)},
                                             events=[('S', D(2025, 7, 1), '일부처분', 0.8, 0.6, 100 * M, 'Y', None, None, None, None, CE.GAIN)]))
        ck.true('D2 해외 verify exit 0(V09 영업권 환산차이, V17)', code == 0, str(fails(rows)[:3]))
        ck.eq('D2 해외 영업권 기말 27천 USD x 1,200', last(R)['cons'].get('영업권'), 27 * 1200 * 1000, tol=1)

        # ---------------------------------------------------------------- E 불균등 유상증자
        R, rows, code, wdir = run(td, 'E', dict(p=0.6, cost=250 * M, p_inv={2: 60 * M},
                                               s_cap={2: {'자본금': 20 * M, '주식발행초과금': 80 * M}},
                                               events=[('S', D(2025, 1, 1), '유상증자', 0.6, 0.65, 60 * M, 'Y', 100 * M)]))
        P = last(R)
        ck.true('E verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('E 비지배 조정 0.35 x 450 - 0.4 x 350', P['fs']['nci'].get('eqtx'), (0.35 * 450 - 0.4 * 350) * M)
        ck.eq('E 자본거래 차액(대변) -60 + 0.65 x 450 - 0.6 x 350', P['cons'].get(ACC_I), -(-60 + 0.65 * 450 - 0.6 * 350) * M)
        ck.eq('E 비지배지분 0.35 x 490', P['fs']['nci']['close'], 0.35 * 490 * M)
        ck.eq('E 종속 자본금 상계 후 0', P['cons'].get('주식발행초과금', 0), 0)
        ck.eq('E 종속기업 재무활동(외부 납입) 40', cf_line(P, '자본 거래'), 40 * M)
        ck.eq('E 지배기업 납입 투자 줄 0', cf_line(P, '종속기업투자 지분 거래'), 0)
        ck.true('E 렌더 게이트', _render_ok(wdir, os.path.join(td, 'E.xlsx')))

        # ---------------------------------------------------------------- F 자기주식 취득
        R, rows, code, _ = run(td, 'F', dict(p=0.6, cost=250 * M, s_cap={2: {'자기주식': -50 * M}},
                                            events=[('S', D(2025, 1, 1), '자기주식취득', 0.6, 2 / 3, 0, 'Y', 50 * M)]))
        P = last(R)
        ck.true('F verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('F 비지배 조정 1/3 x 300 - 0.4 x 350', P['fs']['nci'].get('eqtx'), (300 / 3 - 140) * M, tol=1)
        ck.eq('F 자본거래 차액(차변 10)', P['cons'].get(ACC_I), (0.6 * 350 - 2 / 3 * 300) * M, tol=1)
        ck.eq('F 비지배지분 1/3 x 340', P['fs']['nci']['close'], 340 / 3 * M, tol=2)
        ck.eq('F 자기주식 상계 후 0', P['cons'].get('자기주식', 0), 0)

        # ---------------------------------------------------------------- G 해외종속 OCI 재귀속
        usd = {'acq': 1000, 1: (1100, 1050), 2: (1200, 1150)}
        R, rows, code, wdir = run(td, 'G', dict(p=0.6, cost=180 * M, usd=usd, p_inv={2: 90 * M},
                                               events=[('S', D(2025, 1, 1), '추가취득', 0.6, 0.8, 90 * M, 'Y')]))
        P = last(R)
        na24 = 350 * 1100 / 1000                     # M
        cta24 = na24 - (300 + 50 * 1.05)            # 32.5
        na25 = 390 * 1.2
        cta25 = na25 - (300 + 50 * 1.05 + 40 * 1.15)
        ck.true('G verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('G 2024 해외사업환산손익 지배 0.6 x 32.5', R['periods'][0]['cons'].get('해외사업환산손익'), -0.6 * cta24 * M, tol=2)
        ck.eq('G 재귀속 후 2025 해외사업환산손익 = 0.8 x 기말 누계', P['cons'].get('해외사업환산손익'), -0.8 * cta25 * M, tol=2)
        ck.eq('G 자본거래 차액 = 90 - 0.2 x 385 + 0.2 x 32.5', P['cons'].get(ACC_I), (90 - 0.2 * na24 + 0.2 * cta24) * M, tol=2)
        ck.eq('G 자본변동표 지분변동 OCI 재귀속', P['fs']['ce']['mv']['eqtx'].get('기타포괄손익누계액'), 0.2 * cta24 * M, tol=2)
        ck.eq('G 비지배지분 0.2 x 468', P['fs']['nci']['close'], 0.2 * na25 * M, tol=2)
        ck.eq('G 비지배 OCI 0.2 x 당기 환산차이', P['fs']['nci']['oci'], 0.2 * (cta25 - cta24) * M, tol=2)
        ck.true('G V09 PASS', all(r['result'] == 'PASS' for r in rows_of(rows, 'V09')))
        ck.true('G 렌더 게이트', _render_ok(wdir, os.path.join(td, 'G.xlsx')))

        # ---------------------------------------------------------------- H 기중 이벤트 귀속 안분
        for nm, wv, w_in in (('H', (D(2025, 7, 1) - D(2025, 1, 1)).days / 365, None), ('H2', 0.25, 0.25)):
            R, rows, code, _ = run(td, nm, dict(p=0.6, cost=250 * M, p_inv={2: 90 * M},
                                               events=[('S', D(2025, 7, 1), '추가취득', 0.6, 0.8, 90 * M, 'Y', None, None, w_in)]))
            P = last(R)
            na_e = (350 + 40 * wv) * M
            ck.true(f'{nm} verify exit 0', code == 0, str(fails(rows)[:3]))
            ck.eq(f'{nm} 비지배 순이익 = (0.4w + 0.2(1-w)) x 40', P['fs']['nci_ni'], half_up((0.4 * wv + 0.2 * (1 - wv)) * 40 * M), tol=1)
            ck.eq(f'{nm} 비지배 조정 = -0.2 x NA_e', P['fs']['nci'].get('eqtx'), half_up(-0.2 * na_e), tol=1)
            ck.eq(f'{nm} 자본거래 차액 = 90 - 0.2 x NA_e', P['cons'].get(ACC_I), 90 * M - half_up(0.2 * na_e), tol=1)
            ck.eq(f'{nm} 비지배지분 기말 0.2 x 390', P['fs']['nci']['close'], 78 * M, tol=2)

        # ---------------------------------------------------------------- I 일반기준 2개년, 차감 순서, 이월 단독
        ev_i = [('S', D(2024, 7, 1), '일부처분', 0.8, 0.7, 60 * M, 'Y', None, None, None, None, CE.GAIN),
                ('S', D(2025, 1, 1), '추가취득', 0.7, 0.9, 100 * M, 'Y')]
        spec_i = dict(std=G, policy=PRO, p=0.8, cost=300 * M, p_inv={1: -37.5 * M, 2: 100 * M}, p_gain={1: 22.5 * M}, events=ev_i)
        R, rows, code, wdir = run(td, 'I', spec_i)
        w1 = (D(2024, 7, 1) - D(2024, 1, 1)).days / 366
        na_e1 = (300 + 50 * w1) * M
        d1 = half_up(0.3 * na_e1 - 0.2 * na_e1)
        surplus = 60 * M - d1 - 60 * M * 0.1 / 0.8
        loss = 100 * M - 0.2 * 350 * M
        P1, P2 = R['periods']
        ck.true('I verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('I 2024 연결자본잉여금 = 60 - 0.1 x NA_e - 7.5', P1['cons'].get(SURP), -surplus, tol=1)
        ck.eq('I 2024 영업권 60 x 0.875', P1['cons'].get('영업권'), 52.5 * M)
        ck.eq('I 2025 연결자본잉여금 소진 0', P2['cons'].get(SURP), 0, tol=1)
        ck.eq('I 2025 연결자본조정 = 손실 30 - 잉여금', P2['cons'].get(ADJ), loss - surplus, tol=1)
        ck.eq('I 2025 비지배지분 0.1 x 390', P2['fs']['nci']['close'], 39 * M, tol=2)
        carry = sorted(glob.glob(os.path.join(wdir, '연결이월_2024-12-31.json')))
        ck.true('I 이월 JSON', bool(carry))
        if carry:
            R1, rows1, code1, _ = run(td, 'I1', dict(spec_i, years=(2,), carry=carry[0]))
            Q = last(R1)
            ck.true('I 단독 verify exit 0', code1 == 0, str(fails(rows1)[:3]))
            dif = [a for a in set(P2['cons']) | set(Q['cons']) if round(P2['cons'].get(a, 0) - Q['cons'].get(a, 0))]
            ck.true('I 단독 시산 = 2개년', not dif, str(dif[:5]))
            ck.eq('I 단독 순이익', Q['fs']['ni'], P2['fs']['ni'])
            ck.eq('I 단독 비지배지분', Q['fs']['nci']['close'], P2['fs']['nci']['close'])
            ck.eq('I 단독 현금흐름 기말', Q['cf']['closing'], P2['cf']['closing'])
            ck.true('I 단독 차액 누계', Q.get('eqtx', {}).get('close') == P2.get('eqtx', {}).get('close'))
            # J-2 이월 지분율과 사슬 불일치: 이전 연도 이벤트를 빼면 FAIL
            R3, rows3, code3, _ = run(td, 'J2', dict(spec_i, years=(2,), carry=carry[0],
                                                     events=[('S', D(2025, 1, 1), '추가취득', 0.8, 0.9, 100 * M, 'Y')]))
            ck.true('J 이월 지분율 불일치 V26 FAIL', code3 == 1 and any(r['code'] == 'V26' and r['result'] == 'FAIL' for r in rows3))

        # ---------------------------------------------------------------- J 이벤트 없는 지분율 변동
        R, rows, code, _ = run(td, 'J', dict(p=0.6, cost=250 * M, p_inv={2: 90 * M},
                                            events=[('S', D(2025, 1, 1), '추가취득', 0.55, 0.8, 90 * M, 'Y')]))
        ck.true('J 지분율(전) 불일치 V26 FAIL', code == 1 and any(r['code'] == 'V26' and r['result'] == 'FAIL' for r in rows))
    return ck.done()


def _carry_has(wdir, s, share, close):
    fs = sorted(glob.glob(os.path.join(wdir, '연결이월_2025-12-31.json')))
    if not fs:
        return False
    st = json.load(open(fs[0], encoding='utf-8'))['state']
    return abs(st['subs'][s].get('share', -1) - share) < 1e-9 and st.get('eqtx', {}).get('close') == close


def _form_cap(P, grp):
    f = P['fs'].get('form')
    if not f:
        return None
    v = f['bs']['vals'].get(grp)
    return v if v else None


def _render_ok(wdir, out):
    res, _ = render_gate(wdir, out)
    if res is None:
        return True          # 재계산 엔진 없음: 렌더 게이트 미실시
    rc, txt = res
    if rc != 0:
        print(txt[-600:])
    return rc == 0


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
