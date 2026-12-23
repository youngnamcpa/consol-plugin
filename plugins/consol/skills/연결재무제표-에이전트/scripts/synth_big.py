# -*- coding: utf-8 -*-
"""대규모 합성 입력 생성(회귀 자산, gates --full 대규모 단계).

종속기업 24(해외 6, 기간 중 신규 1), 관계기업 3, 3개 기준일, 블록 25개 이상. 내부 매출·채권채무·미실현 재고·대여금·이자·배당,
내부 유형자산 매각, PPA, 추가취득·일부처분·지배력상실(잔여 관계기업), CF 연결태그(종속취득대가·종속처분대가·지분거래).
  kifrs: 다단계 소유관계(S20 이 S21·S22 보유), 단계취득 없음. 같은 처분손익 계정을 일부처분·지배력상실이 함께 써서 건별 금액 공란(계산값 대사, REVIEW)
  kgaap: 지배기업 직접 보유만, 단계취득(S23, 이전 30% 관계기업), 지분법 장부 종속기업 2, 건별 지배기업 장부 처분손익 금액 입력
배당: 추가취득 연도 S10 배당은 배당일(이벤트 전)을 넣는다.
usage: python synth_big.py <새 입력 폴더> [kifrs|kgaap] [--no-step] [--no-multi] [--step] [--multi]
"""
import datetime as dt
import os
import random
import subprocess
import sys

import openpyxl

PY = sys.executable
SK = os.path.dirname(os.path.abspath(__file__))
D = dt.date
M = 1_000_000
OUT = sys.argv[1]
GAAP = sys.argv[2] if len(sys.argv) > 2 else 'kifrs'
# 기준별 기본 변형: kifrs = 다단계 + 단계취득 없음, kgaap = 직접 보유 + 단계취득 (소유관계와 단계취득 결합은 범위 밖 V01)
NOSTEP = '--no-step' in sys.argv or (GAAP == 'kifrs' and '--step' not in sys.argv)
NOMULTI = '--no-multi' in sys.argv or (GAAP == 'kgaap' and '--multi' not in sys.argv)
GAINAMT = GAAP == 'kgaap'   # 지분변동 시트 건별 지배기업 장부 처분손익 금액
SPLITGAIN = '--split-gain' in sys.argv
rnd = random.Random(20261216)

PER = [1, 2, 3]
PDATE = {1: D(2024, 12, 31), 2: D(2025, 12, 31), 3: D(2026, 12, 31)}
# 통화: {0: 2023 말, k: (기말, 평균)}
RATE = {'KRW': {0: 1, 1: (1, 1), 2: (1, 1), 3: (1, 1)},
        'USD': {0: 1290, 1: (1470, 1360), 2: (1440, 1420), 3: (1400, 1430)},
        'EUR': {0: 1420, 1: (1530, 1475), 2: (1500, 1580), 3: (1600, 1650)},
        'CNY': {0: 180, 1: (200, 190), 2: (197, 196), 3: (205, 200)}}
TAX = {'KRW': 0.2, 'USD': 0.21, 'EUR': 0.25, 'CNY': 0.25}

# 코드, 통화, 지분율(취득일), 취득일, 취득일 환율, 보유회사, 비고
SUBS = [
    ('S01', 'USD', 0.75, D(2024, 1, 1), 1290, 'P'), ('S02', 'USD', 1.0, D(2024, 1, 1), 1290, 'P'),
    ('S03', 'EUR', 0.80, D(2024, 1, 1), 1420, 'P'), ('S04', 'EUR', 0.65, D(2024, 7, 1), 1480, 'P'),
    ('S05', 'USD', 0.90, D(2022, 1, 1), 1180, 'P'), ('S06', 'CNY', 1.0, D(2024, 1, 1), 180, 'P'),
    ('S07', 'KRW', 1.0, D(2021, 1, 1), None, 'P'), ('S08', 'KRW', 0.80, D(2024, 1, 1), None, 'P'),
    ('S09', 'KRW', 0.60, D(2024, 1, 1), None, 'P'), ('S10', 'KRW', 0.60, D(2020, 1, 1), None, 'P'),
    ('S11', 'KRW', 0.90, D(2024, 1, 1), None, 'P'), ('S12', 'KRW', 1.0, D(2019, 1, 1), None, 'P'),
    ('S13', 'KRW', 0.51, D(2024, 1, 1), None, 'P'), ('S14', 'KRW', 0.70, D(2024, 1, 1), None, 'P'),
    ('S15', 'KRW', 0.80, D(2024, 1, 1), None, 'P'), ('S16', 'KRW', 1.0, D(2018, 1, 1), None, 'P'),
    ('S17', 'KRW', 0.75, D(2024, 1, 1), None, 'P'), ('S18', 'KRW', 0.55, D(2022, 1, 1), None, 'P'),
    ('S19', 'KRW', 1.0, D(2024, 1, 1), None, 'P'), ('S20', 'KRW', 0.70, D(2021, 1, 1), None, 'P'),
    ('S21', 'KRW', 0.80, D(2021, 6, 30), None, 'S20'), ('S22', 'KRW', 0.60, D(2022, 1, 1), None, 'S20'),
    ('S23', 'KRW', 0.70, D(2024, 1, 1), None, 'P'), ('S24', 'KRW', 0.85, D(2025, 1, 1), None, 'P'),
]
if NOMULTI:  # 다단계 해제: S21, S22 를 지배기업 직접 보유로
    SUBS = [(c, cc, s, d, r, 'P' if h == 'S20' else h) for c, cc, s, d, r, h in SUBS]
ASSOC = [('A1', 0.25, D(2024, 1, 1)), ('A2', 0.30, D(2024, 1, 1)), ('A3', 0.40, D(2024, 1, 1))]
EQM = {'S08', 'S09'} if GAAP == 'kgaap' else set()   # 지배기업 장부 지분법
STEP = None if NOSTEP else 'S23'
LOC = ('S15', D(2026, 6, 30), 0.30)          # 지배력 상실: 80% 에서 30% 로
ADD = ('S10', D(2025, 7, 1), 0.60, 0.80)      # 추가취득
PART = ('S11', D(2026, 3, 31), 0.90, 0.70)    # 일부처분
NEW2 = 'S24'
info = {c: dict(ccy=cc, share=s, acq=d, acqrate=r, holder=h, tax=TAX[cc]) for c, cc, s, d, r, h in SUBS}
codes = [c for c, *_ in SUBS]
ALL = ['P'] + codes


def first_period(c):
    return 2 if c == NEW2 else 1


def active(c, k):
    if c == 'P':
        return True
    if k < first_period(c):
        return False
    if c == LOC[0] and k == 3:
        return False  # 3기 내부거래 없음(처분 기간)
    return True


def sc(c):  # 규모 단위(기능통화)
    cc = 'KRW' if c == 'P' else info[c]['ccy']
    return {'KRW': 100 * M, 'USD': 80_000, 'EUR': 70_000, 'CNY': 500_000}[cc]


def fx(c):
    return 'KRW' if c == 'P' else info[c]['ccy']


# ---------------- 개시 상태(기능통화) ----------------
st = {}
for c in ALL:
    u = sc(c)
    big = 20 if c == 'P' else rnd.randint(1, 4)
    s = dict(cash=rnd.randint(2, 5) * big * u // 2, ar=rnd.randint(3, 6) * big * u // 2, inv=rnd.randint(2, 5) * big * u // 2,
             loan=0, ppe=rnd.randint(5, 10) * big * u, isub=0, iassoc=0, ap=rnd.randint(2, 4) * big * u // 2,
             bor_ext=rnd.randint(1, 4) * big * u, bor_ic=0, cap=rnd.randint(3, 6) * big * u)
    if c == 'P':
        s['cap'] = 300 * u
        s['cash'] = 400_000 * M
    s['re'] = s['cash'] + s['ar'] + s['inv'] + s['ppe'] - s['ap'] - s['bor_ext'] - s['cap']
    if s['re'] < 0:
        s['cap'] += s['re'] - 2 * big * u
        s['re'] = 2 * big * u
    s['ni_prev'] = 0
    st[c] = s

# 취득 원가(표시통화). 취득일 자본 = 개시 자본(1기 취득) 또는 개시 자본 - 취득 후 누적이익(이전 취득)
acq_eq = {}
for c in codes:
    s = st[c]
    pre = info[c]['acq'] < D(2024, 1, 1)
    accum = (rnd.randint(1, 4) * sc(c) // 2) if pre else 0
    acq_eq[c] = dict(cap=s['cap'], re=s['re'] - accum)
PPA = {'S01': [('건물', '유형자산', 400_000, '상각', 240)], 'S07': [('건물', '유형자산', 1_200 * M, '상각', 300)],
       'S13': [('토지', '유형자산', 800 * M, '비상각', None)], 'S23': [('건물', '유형자산', 600 * M, '상각', 240)],
       'S24': [('고객관계', '무형자산', 900 * M, '상각', 60)], 'S03': [('토지', '유형자산', 250_000, '비상각', None)]}
cost = {}
for c in codes:
    e = acq_eq[c]['cap'] + acq_eq[c]['re'] + sum(x[2] * (1 - info[c]['tax']) for x in PPA.get(c, []))
    rate = info[c]['acqrate'] or 1
    prem = 0.8 if c == 'S14' else rnd.choice([1.05, 1.1, 1.2, 1.3])
    v = info[c]['share'] * e * rate * prem
    if info[c]['holder'] != 'P':
        v = info[c]['share'] * e * prem
    cost[c] = max(1, int(round(v / (72 * M)))) * 72 * M  # 8 백만 단위(처분 비율 끝전 방지)
# 단계취득: 이전 30% 원가 3,000M, 추가 40% 대가 = cost - 3,000M
STEP_PRIOR = dict(cost=3_000 * M, fv=4_200 * M, eqadj=600 * M)
if STEP:
    cost['S23'] = max(cost['S23'], STEP_PRIOR['cost'] + 4_000 * M)
# 지배기업 개시 투자주식
for c in codes:
    h = info[c]['holder']
    if info[c]['acq'] < D(2024, 1, 1):
        st[h]['isub'] += cost[c]
if STEP:
    st['P']['iassoc'] += STEP_PRIOR['cost']
acost = {}
ASSOC_BOOK = '--assoc-book' in sys.argv or True
anet = {}
for a, sh, d in ASSOC:
    anet[a] = dict(cap=rnd.randint(10, 30) * 500 * M, re=rnd.randint(5, 20) * 500 * M)
    acost[a] = int(round(sh * (anet[a]['cap'] + anet[a]['re']) * 1.15 / M)) * M
    st['P']['iassoc'] += acost[a]
# 지배기업 개시 현금과 이익잉여금 재조정
for h in ('P', 'S20'):
    s = st[h]
    s['re'] = s['cash'] + s['ar'] + s['inv'] + s['ppe'] + s['isub'] + s['iassoc'] - s['ap'] - s['bor_ext'] - s['cap']
    if s['re'] < 0:
        s['cash'] += -s['re'] + 10 * sc(h)
        s['re'] = 10 * sc(h)
# 취득일 자본 재계산(재조정 반영, S20 은 이전 취득)
acq_eq['S20'] = dict(cap=st['S20']['cap'], re=st['S20']['re'] - 30 * M)

# ---------------- 기간 내부거래 생성 ----------------
IC = {k: dict(sales=[], bal=[], unr=[], loans=[], intr=[], div=[], cfic=[]) for k in PER}
dom = lambda k: [c for c in ALL if fx(c) == 'KRW' and active(c, k)]
forn = lambda k: [c for c in codes if fx(c) != 'KRW' and active(c, k)]
flows = {k: {c: dict(rev_ic=0, pur_ic=0, ar_ic=0, ap_ic=0, inv_ic=0, loan_new=0, bor_new=0, int_inc=0, int_exp=0,
                     div_inc=0, div_paid=0, eq_inc=0, inv_buy=0, inv_sell_cost=0, inv_sell_px=0, ppe_sell_px=0,
                     ppe_sell_bv=0, ppe_buy_ic=0, div_cash_in=0) for c in ALL} for k in PER}
loans_out = []  # (lender, borrower, amt)
for k in PER:
    F = flows[k]
    dl = dom(k)
    # 국내 매출 40건
    for _ in range(40):
        a, b = rnd.sample(dl, 2)
        amt = rnd.randint(2, 30) * 50 * M
        IC[k]['sales'].append((a, '매출', amt, b, '매출원가', amt, f'{a}에서 {b}로 상품'))
        F[a]['rev_ic'] += amt
        F[b]['pur_ic'] += amt
        if rnd.random() < 0.6:
            bal = amt // 4
            IC[k]['bal'].append((a, '매출채권', bal, b, '매입채무', bal, '외상'))
            F[a]['ar_ic'] += bal
            F[b]['ap_ic'] += bal
        if rnd.random() < 0.35:
            inv = amt // 5
            gm = rnd.choice([0.1, 0.15, 0.2, 0.25])
            IC[k]['unr'].append((a, b, inv, gm, '재고자산', '매출원가', None, ''))
            F[b]['inv_ic'] += inv
    # 지배기업의 해외 종속기업 매출
    for b in forn(k):
        for _ in range(2):
            fxamt = rnd.randint(1, 10) * 50_000 * (5 if fx(b) == 'CNY' else 1)
            avg = RATE[fx(b)][k][1]
            amt = fxamt * avg
            IC[k]['sales'].append(('P', '매출', amt, b, '매출원가', amt, f'수출 {fx(b)} {fxamt:,} x {avg}'))
            F['P']['rev_ic'] += amt
            F[b]['pur_ic'] += fxamt
            if rnd.random() < 0.5:
                fi = fxamt // 5
                IC[k]['unr'].append(('P', b, fi * RATE[fx(b)][k][0], 0.2, '재고자산', '매출원가', None, f'{fx(b)} {fi:,}'))
                F[b]['inv_ic'] += fi
    # 대여금(국내) 신규 3건 + 이자
    for _ in range(3):
        a, b = rnd.sample(dl, 2)
        amt = rnd.randint(5, 20) * 100 * M
        loans_out.append((a, b, amt))
        F[a]['loan_new'] += amt
        F[b]['bor_new'] += amt
        IC[k]['cfic'].append((a, '투자', '대여금의 증가', -amt, f'{b} 대여'))
        IC[k]['cfic'].append((b, '재무', '차입금의 차입', amt, f'{a} 차입'))
    for a, b, amt in loans_out:
        if not (active(a, k) and active(b, k)):
            continue
        IC[k]['bal'].append((a, '단기대여금', amt, b, '차입금', amt, '대여금'))
        it = amt * 4 // 100
        IC[k]['intr'].append((a, '이자수익', it, b, '이자비용', it, '대여금 이자'))
        F[a]['int_inc'] += it
        F[b]['int_exp'] += it
    # 배당
    IC[k]['div'].append(('P', '외부', 5_000 * M, 0, '', '지배기업 주주 배당', None))
    F['P']['div_paid'] += 5_000 * M
    for c in codes:
        if not active(c, k) or rnd.random() < 0.4 or c == NEW2 and k == 2:
            continue
        if c in (STEP,) and k == 1:
            continue
        h = info[c]['holder']
        sh = info[c]['share']
        if c == ADD[0] and k >= 2:
            sh = ADD[3] if k >= 3 else ADD[2]  # 2기 배당은 이벤트 전(연초)로 보고 전 지분율
        if c == PART[0] and k == 3:
            continue
        if fx(c) == 'KRW':
            tot = rnd.randint(2, 10) * 100 * M
            fxv = tot
        else:
            fxv = rnd.randint(2, 6) * 50_000 * (5 if fx(c) == 'CNY' else 1)
            tot = fxv * RATE[fx(c)][k][1]
        rec = int(round(tot * sh))
        IC[k]['div'].append((c, h, tot, rec, '배당금수익', f'{c} 배당', fxv))
        F[c]['div_paid'] += fxv
        if c in EQM:
            F[h]['div_cash_in'] += rec
        else:
            F[h]['div_inc'] += rec
    # 관계기업 배당(관계기업 시트 수취 배당 칸)
    for a, sh, d in ASSOC:
        pass
# 내부 유형자산 매각: P 가 S07 에 매각, 2024-07-01
IC_PPE = ('T1', D(2024, 7, 1), 'P', 'S07', 900 * M, 600 * M, 60)
flows[1]['P']['ppe_sell_px'] += 900 * M
flows[1]['P']['ppe_sell_bv'] += 600 * M
flows[1]['S07']['ppe_buy_ic'] += 900 * M
IC[1]['cfic'].append(('P', '투자', '유형자산의 처분', 900 * M, 'S07 매각'))
IC[1]['cfic'].append(('S07', '투자', '유형자산의 취득', -900 * M, 'P 매입'))

# 관계기업 기간 값
assoc_rows = {}
for a, sh, d in ASSOC:
    na = anet[a]['cap'] + anet[a]['re']
    for k in PER:
        ni = rnd.randint(-2, 8) * 100 * M
        dv = rnd.choice([0, 200 * M, 400 * M])
        na = na + ni - dv
        rec = int(round(dv * sh))
        assoc_rows[(a, k)] = (na, ni, rec)
        flows[k]['P']['div_inc'] += rec

# 지분 이벤트(지배기업 장부)
ev_add_px = 3_000 * M
flows[2]['P']['inv_buy'] += ev_add_px
part_cost = cost[PART[0]] * 20 // 90
part_px = part_cost + 700 * M
flows[3]['P']['inv_sell_cost'] += part_cost
flows[3]['P']['inv_sell_px'] += part_px
loc_cost = cost[LOC[0]] * 50 // 80
loc_px = loc_cost + 1_500 * M
flows[3]['P']['inv_sell_cost'] += loc_cost
flows[3]['P']['inv_sell_px'] += loc_px
# 1기 취득 대가(지배기업/중간지배 지급)
for c in codes:
    if D(2024, 1, 1) <= info[c]['acq'] <= PDATE[1]:
        add = cost[c] - (STEP_PRIOR['cost'] if c == STEP else 0)
        flows[1][info[c]['holder']]['inv_buy'] += add
flows[2]['P']['inv_buy'] += cost[NEW2]

# ---------------- 회사별 원장 ----------------
ACCT = [  # 계정, 공시계정, 유형, 키
    ('현금', '현금및현금성자산', '자산', 'cash'), ('매출채권', '매출채권', '자산', 'ar'), ('재고자산', '재고자산', '자산', 'inv'),
    ('단기대여금', '단기대여금', '자산', 'loan'), ('유형자산', '유형자산', '자산', 'ppe'), ('종속기업투자', '종속기업투자', '자산', 'isub'),
    ('관계기업투자', '관계기업투자', '자산', 'iassoc'), ('매입채무', '매입채무', '부채', 'ap'), ('차입금', '차입금', '부채', 'bor'),
    ('자본금', '자본금', '자본-기타', 'cap'), ('미처분이익잉여금', '이익잉여금', '자본-이익잉여금', 're'),
    ('매출', '매출액', '수익', 'rev'), ('매출원가', '매출원가', '비용', 'cogs'), ('판매관리비', '판매비와관리비', '비용', 'sga'),
    ('감가상각비', '판매비와관리비', '비용', 'dep'), ('이자수익', '금융수익', '수익', 'int_inc'), ('배당금수익', '금융수익', '수익', 'div_inc'),
    ('지분법이익', '지분법이익', '수익', 'eq_inc'), ('무형자산', '무형자산', '자산', 'intang'), ('유형자산처분이익', '기타수익', '수익', 'gain_ppe'),
    ('종속기업투자처분이익', '기타수익', '수익', 'gain_inv'), ('종속기업지분처분이익', '기타수익', '수익', 'gain_part'), ('이자비용', '금융비용', '비용', 'int_exp'), ('법인세비용', '법인세비용', '비용', 'tax'),
]
BAL = {}   # (c, key) : {k: v}
CF = []    # rows
disp_cash = None


def simulate(c, k, F, frac=1.0):
    """frac: 기간 비율(취득 연도 중간 취득, 처분 기간)."""
    s = st[c]
    u = sc(c)
    rev_ext = int(rnd.randint(20, 40) * u * (3 if c == 'P' else 1) * frac)
    rev = rev_ext + F['rev_ic']
    cogs = max(int(rev * rnd.uniform(0.6, 0.72)), int(F['pur_ic'] * 1.1))
    sga = int(rev * rnd.uniform(0.08, 0.14))
    dep = int(s['ppe'] * 0.08 * frac)
    int_exp_ext = int(s['bor_ext'] * 0.05 * frac)
    int_exp = int_exp_ext + F['int_exp']
    int_inc = F['int_inc']
    gain_ppe = F['ppe_sell_px'] - F['ppe_sell_bv']
    gain_inv = F['inv_sell_px'] - F['inv_sell_cost']
    gain_part = (part_px - part_cost) if (SPLITGAIN and c == 'P' and k == 3) else 0
    gain_inv -= gain_part
    eq_inc = F['eq_inc']
    pretax = rev - cogs - sga - dep + int_inc - int_exp + gain_ppe + gain_inv + gain_part
    tax = max(0, int(pretax * (0.22 if c == 'P' else info[c]['tax'])))
    ni = pretax + F['div_inc'] + eq_inc - tax
    ar_end = max(int(s['ar'] * rnd.uniform(0.9, 1.15)), int(F['ar_ic'] * 1.3))
    inv_end = max(int(s['inv'] * rnd.uniform(0.9, 1.15)), int(F['inv_ic'] * 1.5))
    ap_end = max(int(s['ap'] * rnd.uniform(0.9, 1.15)), int(F['ap_ic'] * 1.3))
    capex = int(s['ppe'] * rnd.uniform(0.05, 0.12) * frac) + F['ppe_buy_ic']
    capex_ext = capex - F['ppe_buy_ic']
    ppe_end = s['ppe'] + capex - dep - F['ppe_sell_bv']
    loan_end = s['loan'] + F['loan_new']
    isub_end = s['isub'] + F['inv_buy'] - F['inv_sell_cost'] + F['eq_inc'] - F['div_cash_in']
    iassoc_end = s['iassoc']
    if c == 'P' and k == 1 and STEP:
        iassoc_end -= STEP_PRIOR['cost']
        isub_end += STEP_PRIOR['cost']
    d_ar, d_inv, d_ap = ar_end - s['ar'], inv_end - s['inv'], ap_end - s['ap']
    op = ni + dep - gain_ppe - gain_inv - gain_part - F['div_inc'] - eq_inc - d_ar - d_inv + d_ap + F['div_inc'] + F['div_cash_in']
    inv_cf = -capex_ext - F['ppe_buy_ic'] + F['ppe_sell_px'] - F['loan_new'] - F['inv_buy'] + F['inv_sell_px']
    fin = F['bor_new'] - F['div_paid']
    cash_end = s['cash'] + op + inv_cf + fin
    bor_ext_new = 0
    floor = 2 * u
    if cash_end < floor:
        bor_ext_new = (floor - cash_end) + 5 * u
        cash_end += bor_ext_new
    fin += bor_ext_new
    r = dict(cash=cash_end, ar=ar_end, inv=inv_end, loan=loan_end, ppe=ppe_end, isub=isub_end, iassoc=iassoc_end,
             ap=ap_end, bor=s['bor_ext'] + bor_ext_new + s['bor_ic'] + F['bor_new'], cap=s['cap'],
             re=s['re'] + s['ni_prev'] - F['div_paid'], rev=rev, cogs=cogs, sga=sga, dep=dep, int_inc=int_inc,
             div_inc=F['div_inc'], eq_inc=eq_inc, gain_ppe=gain_ppe, gain_inv=gain_inv, gain_part=gain_part, int_exp=int_exp, tax=tax)
    # 대차 확인
    A = sum(r[x] for x in ('cash', 'ar', 'inv', 'loan', 'ppe', 'isub', 'iassoc'))
    L = r['ap'] + r['bor'] + r['cap'] + r['re'] + ni
    assert A == L, (c, k, A, L)
    cf = [(c, k, '기초현금', None, '기초현금', s['cash'], None, None),
          (c, k, '영업', '당기순이익', '당기순이익', ni, '당기순이익', None),
          (c, k, '영업', '조정', '감가상각비', dep, None, None)]
    if gain_ppe:
        cf.append((c, k, '영업', '조정', '유형자산처분이익', -gain_ppe, None, None))
    if gain_inv:
        cf.append((c, k, '영업', '조정', '종속기업투자처분이익', -gain_inv, None, None))
    if gain_part:
        cf.append((c, k, '영업', '조정', '종속기업지분처분이익', -gain_part, None, None))
    if F['div_inc']:
        cf.append((c, k, '영업', '조정', '배당금수익', -F['div_inc'], None, None))
    if eq_inc:
        cf.append((c, k, '영업', '조정', '지분법이익', -eq_inc, None, None))
    cf += [(c, k, '영업', '자산부채변동', '매출채권의 감소(증가)', -d_ar, None, None),
           (c, k, '영업', '자산부채변동', '재고자산의 감소(증가)', -d_inv, None, None),
           (c, k, '영업', '자산부채변동', '매입채무의 증가(감소)', d_ap, None, None)]
    if F['div_inc'] + F['div_cash_in']:
        cf.append((c, k, '영업', '배당금수취', '배당금의 수취', F['div_inc'] + F['div_cash_in'], None, None))
    if capex:
        cf.append((c, k, '투자', '투자', '유형자산의 취득', -capex, None, None))
    if F['ppe_sell_px']:
        cf.append((c, k, '투자', '투자', '유형자산의 처분', F['ppe_sell_px'], None, None))
    if F['loan_new']:
        cf.append((c, k, '투자', '투자', '대여금의 증가', -F['loan_new'], None, None))
    if F['bor_new'] + bor_ext_new:
        cf.append((c, k, '재무', '재무', '차입금의 차입', F['bor_new'] + bor_ext_new, None, None))
    if F['div_paid']:
        cf.append((c, k, '재무', '재무', '배당금의 지급', -F['div_paid'], None, None))
    return r, ni, cf, bor_ext_new


EXTRA_CF = []  # 지배기업 투자 줄(태그)
EQROWS = []
NI = {}
for k in PER:
    for c in codes + ['P']:
        if c == 'P':
            for x in EQM:
                flows[k]['P']['eq_inc'] += int(round(info[x]['share'] * NI[(x, k)]))
        if c != 'P' and k < first_period(c):
            for key in [a[3] for a in ACCT]:
                BAL.setdefault((c, key), {})[k] = 0
            continue
        F = flows[k][c]
        frac = 1.0
        if c == 'S04' and k == 1:
            frac = 0.5
        if c == LOC[0] and k == 3:
            frac = 0.5
        r, ni, cf, bn = simulate(c, k, F, frac)
        NI[(c, k)] = ni
        s = st[c]
        # 지배기업 투자 줄은 개별 태그로 분해
        if F['inv_buy'] or F['inv_sell_px']:
            if k == 1:
                for x in codes:
                    if info[x]['holder'] == c and D(2024, 1, 1) <= info[x]['acq'] <= PDATE[1]:
                        cf.append((c, k, '투자', '투자', '종속기업의 취득', -(cost[x] - (STEP_PRIOR['cost'] if x == STEP else 0)), '종속취득대가', x))
            if k == 2 and c == 'P':
                cf.append((c, k, '투자', '투자', '종속기업의 취득', -cost[NEW2], '종속취득대가', NEW2))
                cf.append((c, k, '투자', '투자', '종속기업 지분 추가취득', -ev_add_px, '지분거래', ADD[0]))
            if k == 3 and c == 'P':
                cf.append((c, k, '투자', '투자', '종속기업 지분 일부처분', part_px, '지분거래', PART[0]))
                cf.append((c, k, '투자', '투자', '종속기업의 처분', loc_px, '종속처분대가', LOC[0]))
        CF.extend(cf)
        if c == LOC[0] and k == 3:
            disp_cash = r['cash']
            disp_state = dict(r)
            for key in r:
                if key in ('cash', 'ar', 'inv', 'loan', 'ppe', 'isub', 'iassoc', 'ap', 'bor', 'cap', 're'):
                    r[key] = 0
        for key, v in r.items():
            BAL.setdefault((c, key), {})[k] = v
        # 다음 기 상태
        s.update(cash=r['cash'], ar=r['ar'], inv=r['inv'], loan=r['loan'], ppe=r['ppe'], isub=r['isub'], iassoc=r['iassoc'],
                 ap=r['ap'], re=r['re'], ni_prev=ni)
        s['bor_ext'] += bn
        s['bor_ic'] += F['bor_new']
        if c in EQM:
            pass
# 지분법 장부(일반기준): 지배기업 장부 지분법이익 = 지분율 x 순이익. 위 원장은 eq_inc 0 으로 돌렸으므로 사후 보정은 하지 않고
# 지분법 장부 종속기업은 지배기업 장부에서 지분법이익을 별도 반영한 2차 실행으로 만든다(아래 eqm_pass).

# ---------------- 쓰기 ----------------
if os.path.exists(OUT) and os.listdir(OUT):
    sys.exit(f'입력 폴더가 이미 있음(새 이름을 쓴다): {OUT}')
subprocess.run([PY, os.path.join(SK, 'run_consol.py'), 'template', OUT], check=True, capture_output=True)
p = lambda n: os.path.join(OUT, n)


def fill(ws, rows, start=2):
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            ws.cell(i, j).value = v


wb = openpyxl.load_workbook(p('00_연결구조.xlsx'))
setv = {'연결실체명': '합성 대규모 연결', '지배기업 회사코드': 'P', '기준일1': PDATE[1], '기준일2': PDATE[2], '기준일3': PDATE[3],
        '잔액 기준(마감전/마감후)': '마감전'}
if GAAP == 'kgaap':
    setv['적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'] = '일반기업회계기준'
ws = wb['설정']
for r in range(2, ws.max_row + 1):
    if ws.cell(r, 1).value in setv:
        ws.cell(r, 2).value = setv[ws.cell(r, 1).value]
rows = [('P', '지배기업', '지배', 'KRW', 0.22, 1)]
for c in codes:
    i = info[c]
    row = [c, f'종속 {c}', '종속', i['ccy'], i['tax'], i['share'], '종속기업투자', i['acq'], cost[c], i['acqrate'],
           None, None, None, None, 'Y' if c in ('S01', 'S08') else 'N', None, None, '']
    if c == LOC[0]:
        row[10], row[11], row[13] = LOC[1], loc_px, disp_cash
    row += [LOC[2] if c == LOC[0] else None,
            (rnd.choice([5, 8, 10]) if GAAP == 'kgaap' else None),
            ('지분법' if c in EQM else ('원가' if GAAP == 'kgaap' else None))]
    rows.append(tuple(row))
for a, sh, d in ASSOC:
    rows.append((a, f'관계 {a}', '관계기업', 'KRW', 0.2, sh, '관계기업투자', d, acost[a], None, None, None, None, None, 'N', None, None, '',
                 None, (10 if GAAP == 'kgaap' else None), None))
fill(wb['회사'], rows)
acqrows = []
for c in codes:
    acqrows += [(c, '자본금', acq_eq[c]['cap'], ''), (c, '미처분이익잉여금', acq_eq[c]['re'], '')]
for a, sh, d in ASSOC:
    acqrows += [(a, '자본금', anet[a]['cap'], ''), (a, '미처분이익잉여금', anet[a]['re'], '')]
fill(wb['취득시 자본'], acqrows)
DISC = [('현금및현금성자산', '유동자산'), ('매출채권', '유동자산'), ('단기대여금', '유동자산'), ('재고자산', '유동자산'),
        ('유형자산', '비유동자산'), ('무형자산', '비유동자산'), ('영업권', '비유동자산'), ('종속기업투자', '비유동자산'),
        ('관계기업투자', '비유동자산'), ('이연법인세자산', '비유동자산'), ('매입채무', '유동부채'), ('차입금', '유동부채'),
        ('이연법인세부채', '비유동부채'), ('자본금', '자본금'), ('기타포괄손익누계액', '기타포괄손익누계액'), ('이익잉여금', '이익잉여금'),
        ('매출액', '매출액'), ('매출원가', '매출원가'), ('판매비와관리비', '판매비와관리비'), ('기타수익', '기타수익'),
        ('금융수익', '금융수익'), ('지분법이익', '지분법이익'), ('금융비용', '금융비용'), ('법인세비용', '법인세비용')]
fill(wb['공시계정'], [(d, g, i, '재분류' if d == '기타포괄손익누계액' else None) for i, (d, g) in enumerate(DISC, 1)])
ev = [(ADD[0], ADD[1], '추가취득', ADD[2], ADD[3], ev_add_px, 'Y', None, None, None, None, None, '추가 20% 취득'),
      (PART[0], PART[1], '일부처분', PART[2], PART[3], part_px, 'Y', None, None, None, (-part_cost if '--book-chg' in sys.argv else None), ('종속기업지분처분이익' if SPLITGAIN else '종속기업투자처분이익'), '20% 처분')]
if STEP:
    ev.append((STEP, info[STEP]['acq'], '단계취득', 0.30, 0.70, cost[STEP] - STEP_PRIOR['cost'], 'Y', None, None, None, None, None,
               '이전 30% 관계기업', '관계기업', STEP_PRIOR['fv'], STEP_PRIOR['cost'], STEP_PRIOR['eqadj'], 0, 0))
lr = [LOC[0], LOC[1], '지배력상실', 0.80, LOC[2], loc_px, 'Y', None, None, None, None, '종속기업투자처분이익', '50% 처분 잔여 30%']
lr += [None] * (26 - len(lr))
lr += ['관계기업', (loc_cost * 3 // 5 + 300 * M) if GAAP == 'kifrs' else (loc_cost * 3 // 5 + 300 * M), '손익입력', None, None, None]
if GAINAMT:
    lr += [None] * (32 - len(lr)) + [loc_px - loc_cost]
ev.append(tuple(lr))
if GAINAMT:
    ev[1] = tuple(list(ev[1]) + [None] * (32 - len(ev[1])) + [part_px - part_cost])
fill(wb['지분변동'], ev)
if not NOMULTI:
    fill(wb['소유관계'], [('P', 'S20', 0.70, info['S20']['acq'], None, '원가', '종속기업투자', cost['S20'], None, None, None, None, None, None, ''),
                      ('S20', 'S21', 0.80, info['S21']['acq'], None, '원가', '종속기업투자', cost['S21'], None, None, None, None, None, None, ''),
                      ('S20', 'S22', 0.60, info['S22']['acq'], None, '원가', '종속기업투자', cost['S22'], None, None, None, None, None, None, '')])
eqrows = []
for x in sorted(EQM):
    cum = 0
    bv = cost[x]
    for k in PER:
        e = int(round(info[x]['share'] * NI[(x, k)]))
        dv = sum(r[3] for r in IC[k]['div'] if r[0] == x)
        bv = bv + e - dv
        eqrows.append((x, k, bv, cost[x], cum, e, 0, 0, 0, 0, '지분법이익', None, None, ''))
        cum += e
fill(wb['지분법'], eqrows)
fill(wb['관계기업'], [(a, k, assoc_rows[(a, k)][0], assoc_rows[(a, k)][1], 0, 0, None) for a, sh, d in ASSOC for k in PER])
for a, sh, d in ASSOC:
    for k in PER:
        rec = assoc_rows[(a, k)][2]
        if rec:
            IC[k]['div'].append((a, 'P', int(round(rec / sh)), rec, '배당금수익', f'{a} 배당', None))
wb.save(p('00_연결구조.xlsx'))

wb = openpyxl.load_workbook(p('01_회사별.xlsx'))
brow = []
for c in ALL:
    for name, disc, typ, key in ACCT:
        vals = BAL.get((c, key), {})
        if not any(vals.get(k, 0) for k in PER) and key not in ('cash', 'cap', 're') and not (key == 'intang' or (c in PPA and name in [x[1] for x in PPA[c]])):
            continue
        brow.append((c, name, disc, typ) + tuple(vals.get(k, 0) for k in PER))
fill(wb['잔액'], brow)
fill(wb['CF'], CF)
wb.save(p('01_회사별.xlsx'))

wb = openpyxl.load_workbook(p('02_내부거래.xlsx'))
fill(wb['채권채무'], [(k,) + r for k in PER for r in IC[k]['bal']])
fill(wb['수익비용'], [(k,) + r for k in PER for r in IC[k]['sales'] + IC[k]['intr']])
fill(wb['미실현_재고'], [(k,) + r for k in PER for r in IC[k]['unr']])
fill(wb['미실현_유형자산'], [IC_PPE[:7] + ('유형자산', '유형자산', '감가상각비', '유형자산처분이익', '설비 매각', None)])
fill(wb['배당'], [(k, r[0], r[1], r[2], r[3], r[4], r[5], None, (D(2025, 3, 31) if (r[0] == ADD[0] and k == 2) else None))
                  for k in PER for r in IC[k]['div']])
fill(wb['CF내부거래'], [(k,) + r for k in PER for r in IC[k]['cfic']])
wb.save(p('02_내부거래.xlsx'))

wb = openpyxl.load_workbook(p('03_PPA.xlsx'))
fill(wb['PPA'], [(c, it, ac, amt, kind, life, ac if kind == '상각' else None, ('무형자산상각비' if ac == '무형자산' else '감가상각비') if kind == '상각' else None, None)
                 for c, lst in PPA.items() for it, ac, amt, kind, life in lst])
wb.save(p('03_PPA.xlsx'))
wb = openpyxl.load_workbook(p('05_환율.xlsx'))
fill(wb['환율'], [(cc, k, RATE[cc][k][0], RATE[cc][k][1], None) for cc in ('USD', 'EUR', 'CNY') for k in PER])
wb.save(p('05_환율.xlsx'))
n_ic = sum(len(IC[k][x]) for k in PER for x in IC[k])
print(f'입력 {OUT}: 회사 {len(ALL)} (종속 {len(codes)}, 관계 {len(ASSOC)}), 잔액 {len(brow)}행, CF {len(CF)}행, 내부거래 {n_ic}행, 기준 {GAAP}')
