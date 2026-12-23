# -*- coding: utf-8 -*-
"""지배기업 장부 지분법 투자주식의 원가 환원(U02, 분개 종류 지분법환원)과 V15 대사.

사례 (원, 국내, 세율 20%). 같은 경제적 사실을 지배기업 원가법 장부와 지분법 장부 두 가지로 입력한다.
  P 가 S 를 2025-01-01 에 1,000M 에 80% 취득. 취득일 자본 자본금 500M, 이익잉여금 300M
  PPA 건물 +120M(60개월, 세율 20%). 영업권 내용연수 10년(일반기업회계기준 상각)
  S 순이익 2025 100M, 2026 150M. 배당 2025 20M, 2026 50M(지배 몫 80%). S 매도가능증권평가이익 2026 10M(OCI)
  2025 하향 재고 미실현 10M(P 가 S 에 판매, 기말재고 50M x 20%), 2026 실현. 2025 내부매출 100M
  지분법 장부: 지분법이익 = 80% x (S 순이익 - PPA 상각 세후) - 영업권 상각 -/+ 하향 미실현 세후, 투자주식 = 취득원가 + 지분법이익 - 수취배당 + 지분법자본변동
정답은 아래 손계산 식으로 낸다(엔진 모듈 계산 없이).
  1. 지분법 장부 일반기준 2개년: 지분법환원 분개(개시·당기, 기준일·종속회사별), 투자주식 상계 후 0, V15 PASS, 연결 금액 손계산
  2. 원가법 장부 일반기준: 연결 시산·순이익·비지배·현금흐름 활동 합계가 지분법 장부 실행과 같다
  3. KC-EQM-026 대사 방식(당기 지분법이익 역분개 + 기초 장부금액 상계, 전기 지분법손익은 이익잉여금에 그대로)의 연결 금액 = 원가 환원 결과
  4. K-IFRS 별도재무제표 지분법(제1027호 문단 10): 같은 제거 분개, 연결 금액 = 원가법, V15 없음
  5. 이월: 2026 단독 실행 + 2025 이월 JSON(지분법 누계 이월, 기초 칸 공란) = 2개년 2차 연도. 기초 칸 입력도 같은 결과
  6. 회사 장부 오류(지분법이익 5M 과대): 연결 불변, V15 REVIEW(FAIL 아님)와 차이 원인 후보. 영업권 내용연수 미입력이면 원인 후보에 표시
  7. 입력 결함 V01: 장부 기준 규약 밖, 지분법 장부인데 기준일 행 없음
"""
import datetime as dt
import os
import shutil
import sys
from decimal import Decimal, ROUND_HALF_UP

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fill, fails, run_engine, set_settings, tmpdir, consol_io  # noqa: E402

import openpyxl  # noqa: E402

D = dt.date
GAAP, IFRS = '일반기업회계기준', ''
STD_KEY = '적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'


def hr(x):
    return int(Decimal(repr(float(x))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- 가정값
p, t, cost = 0.8, 0.2, 1000 * M
EQ_ACQ = {'자본금': 500 * M, '미처분이익잉여금': 300 * M}
FVD, FVD_LIFE = 120 * M, 60
GW_LIFE_Y = 10
NI_S = {1: 100 * M, 2: 150 * M}
DIV_S = {1: 20 * M, 2: 50 * M}
OCI_S = {1: 0, 2: 10 * M}
U_DOWN = {1: 50 * M * 0.2, 2: 0}            # 하향 기말 미실현 (2026 실현)
P_OWN = {1: 200 * M, 2: 250 * M}           # 지배기업 자체 순이익(투자 수익 제외)
ERR = 5 * M

# ---------------------------------------------------------------- 손계산
NA_acq = sum(EQ_ACQ.values())
DTL0 = FVD * t
GW = cost - p * (NA_acq + FVD - DTL0)                         # 283.2M
AM_FV = FVD * 12 / FVD_LIFE                                   # 연 24M
GW_AM = GW / (GW_LIFE_Y * 12) * 12                            # 연 28.32M
d_un = {1: -(U_DOWN[1] * (1 - t)), 2: U_DOWN[1] * (1 - t)}     # 하향 미실현 세후 순이익 효과
EI = {k: p * (NI_S[k] - AM_FV * (1 - t)) - GW_AM + d_un[k] for k in (1, 2)}
INV_EQ = {1: cost + EI[1] - p * DIV_S[1]}
INV_EQ[2] = INV_EQ[1] + EI[2] - p * DIV_S[2] + p * OCI_S[2]
CEQ = {1: 0, 2: p * OCI_S[2]}
NI_P_COST = {k: P_OWN[k] + p * DIV_S[k] for k in (1, 2)}
NI_P_EQ = {k: P_OWN[k] + EI[k] for k in (1, 2)}
RE_P_COST = {1: 300 * M, 2: 300 * M + NI_P_COST[1]}
RE_P_EQ = {1: 300 * M, 2: 300 * M + NI_P_EQ[1]}
NCI_NI = {k: hr((1 - p) * (NI_S[k] - AM_FV * (1 - t))) for k in (1, 2)}
OWN_NI = {k: P_OWN[k] + p * (NI_S[k] - AM_FV * (1 - t)) - GW_AM + d_un[k] for k in (1, 2)}
GW_CLOSE = {1: GW - GW_AM, 2: GW - 2 * GW_AM}
# 지분법환원 분개 손계산: 기초 누적 지분법손익, 역산 기초 누적 수취배당
CUM_OPEN = {1: 0, 2: EI[1]}
CUM_DIV_OPEN = {1: 0, 2: p * DIV_S[1]}


def build(folder, basis, std=GAAP, years=(1, 2), life=GW_LIFE_Y, err=0, eqm_open=False, eqm_rows=True, basis_raw=None):
    """basis: '원가' 또는 '지분법'. err: 지분법 장부 2026 지분법이익 과대(투자주식도 같은 금액)."""
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    eq = basis == '지분법'
    dates = {1: D(2025, 12, 31), 2: D(2026, 12, 31)}
    st = {'연결실체명': 'P 연결(지분법 환원 합성)', '지배기업 회사코드': 'P', STD_KEY: std}
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = dates[y]
    set_settings(pth('00_연결구조.xlsx'), st)
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    fill(wb['회사'], [['P', '지배 P', '지배', 'KRW', t, 1] + [None] * 12,
                    ['S', '종속 S', '종속', 'KRW', t, p, '종속기업투자', D(2025, 1, 1), cost, None, None, None, None, None, 'N',
                     None, None, '', None, life, basis_raw if basis_raw is not None else basis]])
    fill(wb['취득시 자본'], [('S', a, v, '') for a, v in EQ_ACQ.items()])
    fill(wb['공시계정'], [
        ('현금및현금성자산', '유동자산', 1, ''), ('재고자산', '유동자산', 2, ''), ('매도가능증권', '비유동자산', 3, ''),
        ('유형자산', '비유동자산', 4, ''), ('영업권', '비유동자산', 5, ''), ('종속기업투자', '비유동자산', 6, ''),
        ('이연법인세자산', '비유동자산', 7, ''), ('이연법인세부채', '비유동부채', 8, ''), ('자본금', '자본금', 9, ''),
        ('기타포괄손익누계액', '기타포괄손익누계액', 10, '재분류'), ('이익잉여금', '이익잉여금', 11, ''),
        ('매출액', '매출액', 20, ''), ('매출원가', '매출원가', 21, ''), ('판매비와관리비', '판매비와관리비', 22, ''),
        ('금융수익', '금융수익', 23, ''), ('지분법손익', '기타수익', 24, ''), ('법인세비용', '법인세비용', 25, '')])
    if eq:
        rows = []
        for i, y in enumerate(years, 1):
            e = EI[y] + (ERR if (err and y == 2) else 0)
            cum_open = CUM_OPEN[y] if eqm_open else None
            ceq_open = CEQ[y - 1] if (eqm_open and y > 1) else None
            rows.append(('S', i, None, None, cum_open, e, ceq_open, CEQ[y], None, 0, '지분법이익', '지분법자본변동', None, ''))
        if eqm_rows:
            fill(wb['지분법'], rows)
    wb.save(pth('00_연결구조.xlsx'))
    e2 = ERR if err else 0
    if eq:
        ni_p = {1: NI_P_EQ[1], 2: NI_P_EQ[2] + e2}
        re_p, inv = RE_P_EQ, {1: INV_EQ[1], 2: INV_EQ[2] + e2}
    else:
        ni_p, re_p, inv = NI_P_COST, RE_P_COST, {1: cost, 2: cost}
    ceq = CEQ if eq else {1: 0, 2: 0}
    cash_p = {k: 2500 * M + re_p[k] + ni_p[k] + ceq[k] - inv[k] for k in (1, 2)}
    bal = {
        ('P', '현금', '현금및현금성자산', '자산'): cash_p,
        ('P', '종속기업투자', '종속기업투자', '자산'): inv,
        ('P', '자본금', '자본금', '자본-기타'): {1: 2500 * M, 2: 2500 * M},
        ('P', '미처분이익잉여금', '이익잉여금', '자본-이익잉여금'): re_p,
        ('P', '매출', '매출액', '수익'): {1: 1000 * M, 2: 1000 * M},
        ('P', '매출원가', '매출원가', '비용'): {1: 1000 * M - P_OWN[1], 2: 1000 * M - P_OWN[2]},
        ('S', '현금', '현금및현금성자산', '자산'): {1: 680 * M, 2: 680 * M},
        ('S', '재고자산', '재고자산', '자산'): {1: 200 * M, 2: 200 * M},
        ('S', '매도가능증권', '매도가능증권', '자산'): {1: 0, 2: 110 * M},
        ('S', '유형자산', '유형자산', '자산'): {1: 0, 2: 0},
        ('S', '자본금', '자본금', '자본-기타'): {1: 500 * M, 2: 500 * M},
        ('S', '미처분이익잉여금', '이익잉여금', '자본-이익잉여금'): {1: 300 * M - DIV_S[1], 2: 300 * M - DIV_S[1] + NI_S[1] - DIV_S[2]},
        ('S', '매도가능증권평가이익', '기타포괄손익누계액', '자본-OCI누계'): OCI_S,
        ('S', '매출', '매출액', '수익'): {1: 600 * M, 2: 700 * M},
        ('S', '매출원가', '매출원가', '비용'): {1: 600 * M - NI_S[1], 2: 700 * M - NI_S[2]},
    }
    if eq:
        bal[('P', '지분법이익', '지분법손익', '수익')] = {1: EI[1], 2: EI[2] + e2}
        bal[('P', '지분법자본변동', '기타포괄손익누계액', '자본-OCI누계')] = CEQ
    else:
        bal[('P', '배당금수익', '금융수익', '수익')] = {k: p * DIV_S[k] for k in (1, 2)}
    rows = [list(k) + [v.get(y, 0) for y in years] for k, v in bal.items()]
    adj = '지분법이익' if eq else '배당금수익'
    adj_v = {1: -(EI[1] if eq else p * DIV_S[1]), 2: -((EI[2] + e2) if eq else p * DIV_S[2])}
    cf = []
    for i, y in enumerate(years, 1):
        cf += [('P', i, '기초현금', '', '기초현금', 2800 * M if y == 1 else cash_p[1], '', ''),
               ('P', i, '영업', '당기순이익', '당기순이익', ni_p[y], '당기순이익', ''),
               ('P', i, '영업', '조정', adj, adj_v[y], '', ''),
               ('P', i, '영업', '배당금수취', '배당금의 수취', p * DIV_S[y], '', '')]
        if y == 1:
            cf += [('P', i, '투자', '투자', '종속기업투자의 취득', -cost, '종속취득대가', 'S'),
                   ('S', i, '기초현금', '', '기초현금', 650 * M, '', ''),
                   ('S', i, '영업', '당기순이익', '당기순이익', NI_S[1], '당기순이익', ''),
                   ('S', i, '영업', '자산부채변동', '재고자산의 감소(증가)', -50 * M, '', ''),
                   ('S', i, '재무', '재무', '배당금의 지급', -DIV_S[1], '', '')]
        else:
            cf += [('S', i, '기초현금', '', '기초현금', 680 * M, '', ''),
                   ('S', i, '영업', '당기순이익', '당기순이익', NI_S[2], '당기순이익', ''),
                   ('S', i, '투자', '투자', '매도가능증권의 취득', -100 * M, '', ''),
                   ('S', i, '재무', '재무', '배당금의 지급', -DIV_S[2], '', '')]
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], rows)
    fill(wb['CF'], cf)
    wb.save(pth('01_회사별.xlsx'))
    wb = openpyxl.load_workbook(pth('02_내부거래.xlsx'))
    ks = {y: i for i, y in enumerate(years, 1)}
    if 1 in ks:
        fill(wb['수익비용'], [(ks[1], 'P', '매출', 100 * M, 'S', '매출원가', 100 * M, '내부매출')])
        fill(wb['미실현_재고'], [(ks[1], 'P', 'S', 50 * M, 0.2, '재고자산', '매출원가', None, '')])
    fill(wb['배당'], [(ks[y], 'S', 'P', DIV_S[y], p * DIV_S[y], '배당금수익', '') for y in years])
    wb.save(pth('02_내부거래.xlsx'))
    wb = openpyxl.load_workbook(pth('03_PPA.xlsx'))
    fill(wb['PPA'], [('S', '건물', '유형자산', FVD, '상각', FVD_LIFE, '감가상각누계액', '감가상각비', t)])
    wb.save(pth('03_PPA.xlsx'))
    return folder


def eqm_lines(P, sec=None, acct=None):
    return [e for e in P['entries'] if e['kind'] == '지분법환원' and (sec is None or e['sec'] == sec) and (acct is None or e['acct'] == acct)]


def amt(lines):
    return sum(e['amt'] for e in lines)


def bs(P, disc, nci=False):
    return sum(x['amt'] for x in P['fs']['bs'] if x['disc'] == disc and bool(x.get('nci')) == nci)


def v15(rows, result=None):
    return [r for r in rows if r['code'] == 'V15' and (result is None or r['result'] == result)]


def same_cons(Pa, Pb):
    return [a for a in set(Pa['cons']) | set(Pb['cons']) if Pa['cons'].get(a, 0) != Pb['cons'].get(a, 0)]


def main():
    C = Check('지분법 장부 원가 환원·V15')
    with tmpdir() as T:
        # 1. 지분법 장부 일반기준
        Re, rows_e, code = run_engine(build(os.path.join(T, 'e'), '지분법'), os.path.join(T, 'we'))
        C.true('지분법 장부 verify exit 0', code == 0, '; '.join(fails(rows_e))[:400])
        for k, P in enumerate(Re['periods'], 1):
            lab = P['label']
            C.true(f'{lab} 지분법환원 분개 블록 = 종속회사 S', eqm_lines(P) and all(e['blk'] == 'S' and e['k'] == k - 1 for e in eqm_lines(P)))
            C.eq(f'{lab} 지분법환원 투자주식 대변 합계 = 장부금액 - 취득원가', -amt(eqm_lines(P, acct='종속기업투자')), INV_EQ[k] - cost, tol=0)
            C.eq(f'{lab} 당기 지분법이익 제거', amt(eqm_lines(P, '당기', '지분법이익')), hr(EI[k]), tol=0)
            C.eq(f'{lab} 당기 수취배당 배당금수익 인식', amt(eqm_lines(P, '당기', '배당금수익')), -p * DIV_S[k], tol=0)
            C.eq(f'{lab} 개시 이익잉여금(기초 누적 지분법손익 - 기초 누적 수취배당)', amt(eqm_lines(P, '개시', '미처분이익잉여금')),
                 hr(CUM_OPEN[k]) - hr(CUM_DIV_OPEN[k]), tol=0)
            C.eq(f'{lab} 지분법자본변동 제거(개시 + 당기)', amt(eqm_lines(P, acct='지분법자본변동')), CEQ[k], tol=0)
            C.true(f'{lab} 지분법이익 줄 CF 태그(비현금 손익조정)', all(e['cf'] == '지분법이익' for e in eqm_lines(P, '당기', '지분법이익')))
            C.true(f'{lab} 블록 구간별 대차 0', all(amt(eqm_lines(P, s)) == 0 for s in ('개시', '당기')))
            C.eq(f'{lab} 투자주식 상계 후 0', P['cons'].get('종속기업투자', 0), 0, tol=0)
            C.eq(f'{lab} 지분법이익 연결 잔액 0', P['cons'].get('지분법이익', 0), 0, tol=0)
            C.eq(f'{lab} 지배 귀속 순이익 손계산', P['fs']['own_ni'], OWN_NI[k], tol=0)
            C.eq(f'{lab} 지배 귀속 순이익 = 지배기업 지분법 장부 순이익', P['fs']['own_ni'], NI_P_EQ[k], tol=0)
            C.eq(f'{lab} 비지배순이익 손계산', P['fs']['nci_ni'], NCI_NI[k], tol=0)
            C.eq(f'{lab} 영업권(상각 후) 손계산', bs(P, '영업권'), GW_CLOSE[k], tol=0)
            C.eq(f'{lab} 기타포괄손익누계액 = S 평가이익 지배 몫', bs(P, '기타포괄손익누계액'), p * OCI_S[k], tol=0)
            info = P['info']['S']['eqm']
            C.eq(f'{lab} 역산 기초 누적 수취배당', info['cum_div_open'], CUM_DIV_OPEN[k], tol=0.5)
        C.true('V15 행 4개 모두 PASS', len(v15(rows_e)) == 4 and all(r['result'] == 'PASS' for r in v15(rows_e)),
               str([(r['name'], r['value'], r['result']) for r in v15(rows_e)])[:300])
        C.true('2차 연도 기초 누적은 같은 실행 이월', Re['periods'][1]['info']['S']['eqm']['src']['cum'] == '이월')
        C.true('지분법환원은 다음 연도 개시 이월 분개에 없음', all(not e['memo'].startswith('개시: ') for e in eqm_lines(Re['periods'][1])))
        C.true('정책 investment_basis REVIEW 없음(장부 기준 입력)', not [r for r in rows_e if r['code'] == 'P' and r['result'] == 'REVIEW'
                                                                and 'investment_basis' in r['name']])

        # 2. 원가법 장부 일반기준: 같은 연결 결과
        Rc, rows_c, code = run_engine(build(os.path.join(T, 'c'), '원가'), os.path.join(T, 'wc'))
        C.true('원가법 장부 verify exit 0', code == 0, '; '.join(fails(rows_c))[:400])
        for Pc, Pe in zip(Rc['periods'], Re['periods']):
            lab = Pe['label']
            nz = lambda d: {a: v for a, v in d.items() if v}
            dif = [a for a in set(nz(Pc['cons'])) | set(nz(Pe['cons'])) if Pc['cons'].get(a, 0) != Pe['cons'].get(a, 0)]
            C.true(f'{lab} 연결 시산(0 아닌 계정) 원가법 장부 = 지분법 장부', not dif, str([(a, Pc['cons'].get(a), Pe['cons'].get(a)) for a in dif[:4]]))
            for key in ('ni', 'own_ni', 'nci_ni'):
                C.eq(f'{lab} {key} 원가법 = 지분법', Pe['fs'][key], Pc['fs'][key], tol=0)
            C.eq(f'{lab} 비지배지분 원가법 = 지분법', Pe['fs']['nci']['close'], Pc['fs']['nci']['close'], tol=0)
            C.true(f'{lab} 현금흐름 활동 합계 원가법 = 지분법', Pe['cf']['acts'] == Pc['cf']['acts'] and Pe['cf']['closing'] == Pc['cf']['closing'],
                   f"{Pe['cf']['acts']} / {Pc['cf']['acts']}")
            C.true(f'{lab} 원가법 장부에는 지분법환원 분개 없음', not eqm_lines(Pc))
        C.true('원가법 장부 V15 생략(행 없음)', not v15(rows_c))
        C.true('원가법 장부 INFO(원가 장부 종속기업)', any(r['code'] == 'P' and r['result'] == 'INFO' and 'investment_basis' in r['name']
                                                    for r in rows_c))

        # 3. KC-EQM-026 대사 방식: 당기 지분법이익 역분개, 기초 장부금액(당기 수취배당 차감)을 S 자본(기초 - 배당)과 상계, 전기 지분법손익은 그대로
        P2 = Re['periods'][1]
        inv_after_u1 = INV_EQ[2] - EI[2] - p * OCI_S[2]          # 당기 지분법이익·자본변동 역분개 후 = 기초 장부금액 - 당기 수취배당
        gw_beg = GW - GW_AM                                      # 기초 미상각 영업권
        fv_beg = (FVD - AM_FV) * (1 - t)                         # 기초 FV 차액 순액
        un_beg = U_DOWN[1] * (1 - t)                             # 기초 하향 미실현 세후(투자주식에서 차감되어 있음)
        s_eq_beg = NA_acq - DIV_S[1] + NI_S[1] - DIV_S[2]        # S 기초 자본 - 당기 배당
        C.eq('KC-EQM-026 상계 대차: 투자 = 지분 x (S 자본 + FV) + 영업권 - 하향 미실현', inv_after_u1,
             p * (s_eq_beg + fv_beg) + gw_beg - un_beg, tol=1)
        re_direct = RE_P_EQ[2] + NI_P_EQ[2]                       # 지배기업 지분법 장부 이익잉여금(마감후)이 연결 이익잉여금
        oci_direct = CEQ[2]
        C.eq('KC-EQM-026 연결 이익잉여금 = 원가 환원 결과', bs(P2, '이익잉여금'), re_direct, tol=0)
        C.eq('KC-EQM-026 연결 기타포괄손익누계액 = 원가 환원 결과', bs(P2, '기타포괄손익누계액'), oci_direct, tol=0)
        C.eq('KC-EQM-026 연결 지배기업지분 = 지배기업 지분법 장부 순자산', P2['fs']['bs_tot']['자본'] - P2['fs']['nci']['close'],
             2500 * M + re_direct + oci_direct, tol=0)
        nci_direct = (1 - p) * (s_eq_beg + NI_S[2] + OCI_S[2] + (FVD - 2 * AM_FV) * (1 - t))
        C.eq('KC-EQM-026 비지배지분 = 원가 환원 결과', P2['fs']['nci']['close'], nci_direct, tol=1)
        C.eq('KC-EQM-026 영업권 = 원가 환원 결과', bs(P2, '영업권'), gw_beg - GW_AM, tol=0)

        # 4. K-IFRS 별도재무제표 지분법
        Rie, rows_ie, code = run_engine(build(os.path.join(T, 'ie'), '지분법', std=IFRS), os.path.join(T, 'wie'))
        Ric, rows_ic, code2 = run_engine(build(os.path.join(T, 'ic'), '원가', std=IFRS), os.path.join(T, 'wic'))
        C.true('K-IFRS 지분법 장부 verify exit 0', code == 0, '; '.join(fails(rows_ie))[:400])
        for Pa, Pb in zip(Rie['periods'], Ric['periods']):
            nz = lambda d: {a: v for a, v in d.items() if v}
            dif = [a for a in set(nz(Pa['cons'])) | set(nz(Pb['cons'])) if Pa['cons'].get(a, 0) != Pb['cons'].get(a, 0)]
            C.true(f'K-IFRS {Pa["label"]} 지분법 장부 = 원가법 장부 연결 시산', not dif, str(dif[:4]))
            C.true(f'K-IFRS {Pa["label"]} 지분법환원 분개 있음', bool(eqm_lines(Pa)))
        C.true('K-IFRS V15 행 없음', not v15(rows_ie))

        # 5. 이월
        f = build(os.path.join(T, 'e2'), '지분법', years=(2,))
        shutil.copy(os.path.join(T, 'we', '연결이월_2025-12-31.json'), os.path.join(f, '04_전기연결'))
        R, rows, code = run_engine(f, os.path.join(T, 'we2'))
        C.true('이월 단독 verify exit 0', code == 0, '; '.join(fails(rows))[:400])
        Py = R['periods'][0]
        C.true('이월 단독 연결 시산 = 2개년 2차 연도', not same_cons(Py, P2), str(same_cons(Py, P2)[:4]))
        C.true('이월 단독 기초 누적 = 이월 JSON', Py['info']['S']['eqm']['src'] == dict(cum='이월', ceq='이월', req='이월'))
        C.true('이월 단독 V15 PASS', len(v15(rows)) == 2 and all(r['result'] == 'PASS' for r in v15(rows)))
        R, rows, code = run_engine(build(os.path.join(T, 'eo'), '지분법', eqm_open=True), os.path.join(T, 'weo'))
        C.true('기초 칸 입력 = 이월 결과', code == 0 and all(not same_cons(a, b) for a, b in zip(R['periods'], Re['periods'])))

        # 6. 회사 장부 오류: V15 REVIEW
        R, rows, code = run_engine(build(os.path.join(T, 'x'), '지분법', err=1), os.path.join(T, 'wx'))
        C.true('장부 오류 verify exit 0(V15 는 FAIL 아님)', code == 0, '; '.join(fails(rows))[:300])
        C.true('장부 오류 연결 시산 불변', not same_cons(R['periods'][1], P2))
        rv = v15(rows, 'REVIEW')
        C.true('장부 오류 V15 REVIEW 2행(2차 연도 순이익·순자산)', len(rv) == 2 and all(r['value'] == ERR for r in rv),
               str([(r['name'], r['value']) for r in rv]))
        C.true('V15 차이 원인 후보 표시', rv and '차이 원인 후보' in rv[0]['note'] and '지분법 시트 누계 입력' in rv[0]['note'])
        R, rows, code = run_engine(build(os.path.join(T, 'nl'), '지분법', life=None), os.path.join(T, 'wnl'))
        rv = v15(rows, 'REVIEW')
        C.true('영업권 내용연수 미입력 V15 REVIEW 와 원인 후보', code == 0 and rv and '내용연수 미입력' in rv[0]['note'], str([r['note'] for r in rv])[:200])

        # 7. 입력 결함
        R, rows, code = run_engine(build(os.path.join(T, 'b1'), '지분법', basis_raw='시가'), os.path.join(T, 'wb1'))
        C.true('장부 기준 규약 밖 V01', code == 1 and any(r['code'] == 'V01' and '장부 기준' in r['note'] for r in rows))
        R, rows, code = run_engine(build(os.path.join(T, 'b2'), '지분법', eqm_rows=False), os.path.join(T, 'wb2'))
        C.true('지분법 장부 기준일 행 없음 V01', code == 1 and any(r['code'] == 'V01' and '행 없음' in r['note'] for r in rows))
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
