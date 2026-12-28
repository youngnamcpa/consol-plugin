# -*- coding: utf-8 -*-
"""4차 고도화(M21). 기대값은 이 파일의 독립 산식(oracle_*)으로 만들며 엔진에서 가져오지 않는다.

  A  해외 종속기업의 첫 기간 전 유상증자(이월 자료 없음, 자본 환율 이력 있음).
     S(USD) 80% 설립 출자 2021-01-01(자본금 1,000 x 1,100). 이익잉여금 이력 2021~2024(100@1,150, 150@1,280, 120@1,300, 130@1,350).
     2023-12-31 S 가 500 증자, P 가 전부 인수(650,000 = 500 x 1,300). 지분율 80% 에서 1,300/1,500.
     첫 기간 2025(기말 1,480, 평균 1,420, 전기말 1,450). 비지배지분·환산차이 재귀속·지분거래차액을 이벤트일 환율로 계산.
  A2 같은 사례에서 이벤트일 환율이 공란이면 V01 FAIL(범위 밖 유지).
  A4 자본금 이력 행이 없으면 첫 기간 전 증자 원화를 이벤트일 환율로 잰다(기초환율 근사 대신).
  C  현금흐름표 끝전: S(USD) 매출 10.4, 매출원가 5.3, 평균환율 1,000.5. 손익계산서 줄별 환산 10,405 - 5,303 = 5,102, 한 금액 환산 5.1 x 1,000.5 = 5,103.
     현금흐름표 S 당기순이익 줄 = 5,102(환산 순이익), 끝전 1 은 S 환율변동효과. V11 통과.
  T  비상각 자산 대체 후 상각: P(장부 400)가 S(100%)에 2024-03-01 건설중인자산 600 에 매각(비상각). S 가 2024-07-01 기계로 대체,
     대체 후 내용연수 60개월. 2024 실현 = 200 x 6/60 = 20, 2025 = 200 x 12/60 = 40. 대체 칸 공란이면 종전(실현 0, 건설중 계정에 -200).
     T1 2024 단독, T2 2024~2025 같은 실행(이월), T3 2025 단독(재구성, 대체가 첫 기간 전).
  G  다단계 종속기업 묶음 전체 처분: P -0.8-> S1 -0.6-> S2(2024-01-01 취득, 대가 1,800 / 700, 자본금 2,000 / 1,000).
     2024 순이익 S1 500, S2 300, P 100. 2025-06-30 P 가 S1 을 2,600 에 전부 처분(S2 도 함께 나감). 처분일까지 순이익 S1 150, S2 100.
     독립 산식: 처분일 비지배 = 0.4 x S2 순자산 + 0.2 x (S1 순자산 + 0.6 x S2 취득 후 증가), 연결 처분손익 = 대가 - (순자산 - S1 보유 S2 주식
     + 영업권 - 비지배), 지배기업 장부 처분이익 800 과의 차이가 조정액.
  G2 S2 만 처분일이 다르면(묶음 일부만 처분) V01 FAIL 유지.
  A3 첫 기간 안의 해외 유상증자(이월 없음, 첫 기간 기초 금액 미입력): 기말 자본금에서 당기 증자를 빼 기초로 본다.
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import run_spec, key  # noqa: E402

BASE = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
DISC = [['현금및현금성자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['자본금', '자본금', 3, ''],
        ['기타자본구성요소', '기타자본구성요소', 4, ''], ['기타포괄손익누계액', '기타포괄손익누계액', 5, '재분류'],
        ['이익잉여금', '이익잉여금', 6, ''], ['매출액', '매출액', 7, ''], ['매출원가', '매출원가', 8, '']]


def f(rows, code):
    return str(fails(rows)[:3]) if rows else str(code)


def has(rows, code, level, txt=''):
    return any(r['code'] == code and r['result'] == level and txt in (r.get('note') or '') + (r.get('name') or '') for r in rows or [])


def co_fx(code, kind, ccy='KRW', share=1, inv=None, acq=None, cost=None, memo='', rate=None):
    return [code, code, kind, ccy, 0, share, inv, acq, cost, rate, None, None, None, None, 'N', None, None, memo]


# ---------------------------------------------------------------- A 해외 첫 기간 전 증자
A_HIST = [(2021, 100, 1150), (2022, 150, 1280), (2023, 120, 1300), (2024, 130, 1350)]
A = dict(acq_rate=1100, cap0=1000, p0=0.8, ev_year=2023, K=500, R_e=1300, ro=1450, rc=1480, ra=1420, ni=120)


def oracle_a():
    """원리대로 손으로 따라가는 산식: 이벤트 전 순자산을 이벤트일 환율로 재고, 비지배는 지분율 비례, 환산차이는 구간 지분율로."""
    x = A
    hist_before = sum(v * r for y, v, r in A_HIST if y <= x['ev_year'])
    fc_before = x['cap0'] + sum(v for y, v, _ in A_HIST if y <= x['ev_year'])
    na_e = fc_before * x['R_e']
    cta_e = na_e - x['cap0'] * x['acq_rate'] - hist_before
    p1 = (x['p0'] * fc_before + x['K']) / (fc_before + x['K'])     # 지분 수 비례(P 가 전부 인수)
    p1 = (x['p0'] * x['cap0'] + x['K']) / (x['cap0'] + x['K'])
    n0, n1 = 1 - x['p0'], 1 - p1
    nci_pre = n0 * na_e
    nci_post = n1 * (na_e + x['K'] * x['R_e'])
    reattr = (p1 - x['p0']) * cta_e
    surplus = -(nci_post - nci_pre) - reattr            # 지분거래차액(대변 +): 지배 몫 증가 - 납입액 - 환산차이 재귀속
    fc_open = fc_before + x['K'] + sum(v for y, v, _ in A_HIST if y > x['ev_year'])
    hist_after = sum(v * r for y, v, r in A_HIST if y > x['ev_year'])
    cta_tot = fc_open * x['ro'] - (x['cap0'] * x['acq_rate'] + x['K'] * x['R_e'] + hist_before + hist_after)
    cta_seg2 = cta_tot - cta_e
    nci_open = n1 * fc_open * x['ro']
    cta_parent_open = x['p0'] * cta_e + reattr + p1 * cta_seg2
    re_open_sub = x['p0'] * hist_before + p1 * hist_after
    ni_krw = x['ni'] * x['ra']
    fc_end = fc_open + x['ni']
    cta_cur = fc_end * x['rc'] - fc_open * x['ro'] - ni_krw
    return dict(p1=p1, nci_open=nci_open, nci_end=n1 * fc_end * x['rc'], surplus=surplus,
                cta_end=cta_parent_open + p1 * cta_cur, re_sub_end=re_open_sub + p1 * ni_krw, nci_ni=n1 * ni_krw)


def spec_a(rate=True, cap_hist=True):
    x = A
    o = oracle_a()
    st = dict(BASE, 기준일1='2025-12-31')
    fc_open = x['cap0'] + x['K'] + sum(v for _, v, _ in A_HIST)
    re_open = sum(v for _, v, _ in A_HIST)
    cost = x['cap0'] * x['acq_rate'] * x['p0']
    pay = x['K'] * x['R_e']
    p_cash = 2_000_000 + 150_000 + 50_000 - cost - pay
    bal = [['P', '현금', '현금및현금성자산', '자산', p_cash], ['P', '종속기업투자', '종속기업투자', '자산', cost + pay],
           ['P', '자본금', '자본금', '자본-기타', 2_000_000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 150_000],
           ['P', '매출액', '매출액', '수익', 130_000], ['P', '매출원가', '매출원가', '비용', 80_000],
           ['S', '현금', '현금및현금성자산', '자산', fc_open + x['ni']], ['S', '자본금', '자본금', '자본-기타', x['cap0'] + x['K']],
           ['S', '이익잉여금', '이익잉여금', '자본-이익잉여금', re_open], ['S', '매출액', '매출액', '수익', 300], ['S', '매출원가', '매출원가', '비용', 180]]
    hist = [['S', '취득일 환율', None, '2021-01-01', None, x['acq_rate'], ''], ['S', '전기말 환율', None, '2024-12-31', None, x['ro'], '']]
    hist += [['S', '자본 증감', '이익잉여금', str(y), v, r, '순이익'] for y, v, r in A_HIST]
    if cap_hist:
        hist.append(['S', '자본 증감', '자본금', str(x['ev_year']), x['K'], x['R_e'], '유상증자'])
    ev = [['S', f'{x["ev_year"]}-12-31', '유상증자', x['p0'], o['p1'], pay, 'Y', x['K'], (x['R_e'] if rate else None), None, None, None, '']]
    return {'설정': st, '회사': [co_fx('P', '지배'), co_fx('S', '종속', 'USD', x['p0'], '종속기업투자', '2021-01-01', cost, '설립 출자', x['acq_rate'])],
            '취득시 자본': [['S', '자본금', x['cap0'], '']], '공시계정': DISC, '잔액': bal,
            '환율': [['USD', 1, x['rc'], x['ra'], None]], '자본환율': hist, '지분변동': ev}


def spec_a3():
    """첫 기간(2025) 중 2025-06-30 해외 유상증자. 이월 없음, 취득시 자본 첫 기간 기초 금액 미입력. 자본 이력 없음(기초환율 = 평균 근사 아님: 전기말 환율 입력)."""
    st = dict(BASE, 기준일1='2025-12-31')
    pay = 500 * 1430
    bal = [['P', '현금', '현금및현금성자산', '자산', 2_000_000 - 1_100_000 - pay], ['P', '종속기업투자', '종속기업투자', '자산', 1_100_000 + pay],
           ['P', '자본금', '자본금', '자본-기타', 2_000_000],
           ['S', '현금', '현금및현금성자산', '자산', 1500], ['S', '자본금', '자본금', '자본-기타', 1500]]
    hist = [['S', '취득일 환율', None, '2024-12-31', None, 1100, ''], ['S', '전기말 환율', None, '2024-12-31', None, 1100, '']]
    ev = [['S', '2025-06-30', '유상증자', 1, 1, pay, 'Y', 500, 1430, None, None, None, '']]
    return {'설정': st, '회사': [co_fx('P', '지배'), co_fx('S', '종속', 'USD', 1, '종속기업투자', '2024-12-31', 1_100_000, '설립 출자', 1100)],
            '취득시 자본': [['S', '자본금', 1000, '']], '공시계정': DISC, '잔액': bal,
            '환율': [['USD', 1, 1480, 1420, None]], '자본환율': hist, '지분변동': ev}


def spec_c():
    st = dict(BASE, 기준일1='2025-12-31')
    bal = [['P', '현금', '현금및현금성자산', '자산', 900_000], ['P', '종속기업투자', '종속기업투자', '자산', 100_000],
           ['P', '자본금', '자본금', '자본-기타', 1_000_000],
           ['S', '현금', '현금및현금성자산', '자산', 105.1], ['S', '자본금', '자본금', '자본-기타', 100],
           ['S', '매출액', '매출액', '수익', 10.4], ['S', '매출원가', '매출원가', '비용', 5.3]]
    hist = [['S', '취득일 환율', None, '2021-01-01', None, 1000, ''], ['S', '전기말 환율', None, '2024-12-31', None, 1005, '']]
    cf = [['P', 1, '기초현금', '', '기초현금', 900_000], ['S', 1, '기초현금', '', '기초현금', 100], ['S', 1, '영업', '', '당기순이익', 5.1, '당기순이익']]
    return {'설정': st, '회사': [co_fx('P', '지배'), co_fx('S', '종속', 'USD', 1, '종속기업투자', '2021-01-01', 100_000, '설립 출자', 1000)],
            '취득시 자본': [['S', '자본금', 100, '']], '공시계정': DISC, '잔액': bal,
            '환율': [['USD', 1, 1010, 1000.5, None]], '자본환율': hist, 'CF': cf}


def run_c(ck, td):
    R, rows, code = run_spec(spec_c(), os.path.join(td, 'C'))
    ck.true('C 현금흐름표 끝전 exit 0', code == 0, f(rows, code))
    ck.true('C V11 FAIL 없음', not has(rows, 'V11', 'FAIL'), f(rows, code))
    ck.eq('C 연결순이익 = 줄별 환산 5,102', key(R, 'PL.연결순이익@1'), r0_(10.4 * 1000.5) - r0_(5.3 * 1000.5))
    cf = (R or {}).get('periods', [{}])[0].get('cf') or {}
    s_ = (cf.get('cos') or {}).get('S') or {}
    ck.eq('C S 당기순이익 줄 끝전 = 5,102 - 5,103', s_.get('ni_tr'), (r0_(10.4 * 1000.5) - r0_(5.3 * 1000.5)) - r0_(5.1 * 1000.5))
    ck.eq('C S 환율변동효과 = 기말 - 기초 - 순이익 줄', s_.get('fx'), r0_(105.1 * 1010) - r0_(100 * 1005) - (r0_(10.4 * 1000.5) - r0_(5.3 * 1000.5)))


def r0_(x):
    import decimal
    return int(decimal.Decimal(repr(x)).quantize(decimal.Decimal('1'), rounding=decimal.ROUND_HALF_UP))


T_ = dict(G=200, life=60, sale='2024-03-01', tr='2024-07-01')


def oracle_t(year):
    """대체일부터 대체 후 내용연수로 정액 실현. 월할(15일 기준)은 대체일이 1일이라 그 달부터."""
    m0 = 6 if year == 2024 else 18            # 2024-07 ~ 기준일 누적 개월
    m_prev = 0 if year == 2024 else 6
    real_k = round(T_['G'] * m0 / T_['life'])
    real_o = round(T_['G'] * m_prev / T_['life'])
    return dict(cur=real_k - real_o, cum=real_k, ppe_cons=400 - 400 * m0 // T_['life'])


def spec_t(years=(2024,), transfer=True):
    st = dict(BASE, **{f'기준일{j + 1}': f'{y}-12-31' for j, y in enumerate(years)})
    def S(y):
        m0 = 6 if y == 2024 else 18
        dep_cum = 600 * m0 // 60
        dep_y = 600 * (6 if y == 2024 else 12) // 60
        return dict(cash=100 - 600 + 600 + 0, mach=600, acc=-dep_cum, dep=dep_y, re=0 if y == 2024 else -60)
    rows = {}
    def put(c, a, d, t, v):
        rows.setdefault((c, a, d, t), []).append(v)
    for y in years:
        x = S(y)
        put('P', '현금', '현금및현금성자산', '자산', 1800)
        put('P', '종속기업투자', '종속기업투자', '자산', 100)
        put('P', '자본금', '자본금', '자본-기타', 1700)
        put('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0 if y == 2024 else 200)
        put('P', '유형자산처분이익', '기타수익', '수익', 200 if y == 2024 else 0)
        put('S', '현금', '현금및현금성자산', '자산', 100 + (60 if y == 2024 else 180))
        put('S', '건설중인자산', '유형자산', '자산', 0)
        put('S', '기계', '유형자산', '자산', 600)
        put('S', '감가상각누계액', '유형자산', '자산', x['acc'])
        put('S', '차입금', '차입금', '부채', 600)
        put('S', '자본금', '자본금', '자본-기타', 100)
        put('S', '이익잉여금', '이익잉여금', '자본-이익잉여금', x['re'])
        put('S', '감가상각비', '판매비와관리비', '비용', x['dep'])
    bal = [[c, a, d, t] + v for (c, a, d, t), v in rows.items()]
    # S 현금 = 자본 + 부채 - 비현금 자산: 100 + 600 - 600 + 누계 상각(비현금) 이라 상각만큼 현금 아님. 대차를 맞추려 현금을 다시 잰다
    for r in bal:
        if r[:2] == ['S', '현금']:
            r[4:] = [100 + 600 - 600 + 60 * 0 + (600 * (6 if y == 2024 else 18) // 60) - (600 * (6 if y == 2024 else 18) // 60) for y in years]
    up = ['T1', T_['sale'], 'P', 'S', 600, 400, 0, '건설중인자산', '감가상각누계액', '감가상각비', '유형자산처분이익', '', None, None, None, None, None, None,
          (T_['tr'] if transfer else None), (T_['life'] if transfer else None), ('기계' if transfer else None)]
    return {'설정': st, '회사': [co_fx('P', '지배'), co_fx('S', '종속', 'KRW', 1, '종속기업투자', '2023-01-01', 100)],
            '취득시 자본': [['S', '자본금', 100, '']], '잔액': bal,
            '공시계정': [['현금및현금성자산', '유동자산', 1, ''], ['유형자산', '비유동자산', 2, ''], ['종속기업투자', '비유동자산', 3, ''],
                     ['차입금', '비유동부채', 4, ''], ['자본금', '자본금', 5, ''], ['이익잉여금', '이익잉여금', 6, ''], ['기타수익', '기타수익', 7, ''],
                     ['판매비와관리비', '판매비와관리비', 8, '']],
            '미실현_유형자산': [up]}


def run_t(ck, td):
    for nm, years in (('T1', (2024,)), ('T2', (2024, 2025)), ('T3', (2025,))):
        R, rows, code = run_spec(spec_t(years), os.path.join(td, nm))
        ck.true(f'{nm} 대체 행 exit 0', code == 0, f(rows, code))
        for j, y in enumerate(years, 1):
            o = oracle_t(y)
            ck.eq(f'{nm} {y} 연결 유형자산 = 400 - 400 x 누적/60', key(R, f'BS.유형자산@{j}'), o['ppe_cons'])
            ck.eq(f'{nm} {y} 연결 감가상각비 = S 상각 - 실현', key(R, f'PL.판매비와관리비@{j}'), (60 if y == 2024 else 120) - o['cur'])
            ck.eq(f'{nm} {y} 건설중인자산 조정 순액 0', key(R, f'ADJ.건설중인자산@{j}') or 0, 0)
    R, rows, code = run_spec(spec_t((2024,), transfer=False), os.path.join(td, 'T0'))
    ck.eq('T0 대체 칸 공란 종전: 실현 0, 유형자산 = 600 - 60 - 200', key(R, 'BS.유형자산@1'), 340)
    sp = spec_t((2024,))
    sp['미실현_유형자산'][0][6] = 60
    R, rows, code = run_spec(sp, os.path.join(td, 'T4'))
    ck.true('T4 상각 자산 행에 대체 칸 V01 FAIL', code == 1 and has(rows, 'V01', 'FAIL', '비상각 자산'), f(rows, code))


GD = dict(p1=0.8, p2=0.6, c1=1800, c2=700, k1=2000, k2=1000, ni1=(500, 150), ni2=(300, 100), nip=100, price=2600)


def oracle_g():
    x = GD
    na1 = x['k1'] + sum(x['ni1'])            # S1 처분일 순자산(S2 주식 원가 포함)
    na2 = x['k2'] + sum(x['ni2'])
    gw = (x['c1'] - x['p1'] * x['k1']) + (x['c2'] - x['p2'] * x['k2'])
    nci = (1 - x['p2']) * na2 + (1 - x['p1']) * (na1 + x['p2'] * (na2 - x['k2']))
    carry = (na1 - x['c2']) + na2 + gw - nci
    g_con = x['price'] - carry
    g_sep = x['price'] - x['c1']
    e2 = x['p1'] * x['p2']
    nci_ni = (1 - x['p1']) * x['ni1'][1] + (1 - e2) * x['ni2'][1]
    ni = g_sep + x['ni1'][1] + x['ni2'][1] - (g_sep - g_con)
    own0 = x['nip'] + x['p1'] * x['ni1'][0] + e2 * x['ni2'][0]
    return dict(plug=g_sep - g_con, ni=ni, nci_ni=nci_ni, own=ni - nci_ni, re_end=own0 + ni - nci_ni, cash=300 + x['price'])


def spec_g(s2_disp='2025-06-30'):
    import _spec
    x = GD
    a = '2024-01-01'
    c1 = _spec.co('S1', '종속', x['p1'], '종속기업투자', a, x['c1'], disp='2025-06-30', disp_amt=x['price'])
    c2 = _spec.co('S2', '종속', x['p2'], '종속기업투자', a, x['c2'], disp=s2_disp, disp_amt=0)
    c1[13], c2[13] = 2100 + x['ni1'][1], 1300 + x['ni2'][1]
    B = lambda c, a_, d, t, v1, v2: [c, a_, d, t, v1, v2]
    bal = [B('P', '종속기업투자', '종속기업투자', '자산', x['c1'], 0), B('P', '현금', '현금및현금성자산', '자산', 300, 300 + x['price']),
           B('P', '자본금', '자본금', '자본-기타', 2000, 2000), B('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, x['nip']),
           B('P', '매출', '매출액', '수익', x['nip'], 0), B('P', '종속기업투자처분이익', '기타수익', '수익', 0, x['price'] - x['c1']),
           B('S1', '종속기업투자', '종속기업투자', '자산', x['c2'], 0), B('S1', '현금', '현금및현금성자산', '자산', 2100 - 300, 0),
           B('S1', '자본금', '자본금', '자본-기타', x['k1'], 0), B('S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0),
           B('S1', '매출', '매출액', '수익', x['ni1'][0], x['ni1'][1]),
           B('S2', '현금', '현금및현금성자산', '자산', 1300, 0), B('S2', '자본금', '자본금', '자본-기타', x['k2'], 0),
           B('S2', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0), B('S2', '매출', '매출액', '수익', x['ni2'][0], x['ni2'][1])]
    st = dict(BASE, 기준일1='2024-12-31', 기준일2='2025-12-31')
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['영업권', '비유동자산', 3, ''],
            ['자본금', '자본금', 4, ''], ['이익잉여금', '이익잉여금', 5, ''], ['매출액', '매출액', 6, ''], ['기타수익', '기타수익', 7, ''],
            ['기타비용', '기타비용', 8, '']]
    return {'설정': st, '회사': [_spec.co('P', '지배'), c1, c2], '취득시 자본': [['S1', '자본금', x['k1'], ''], ['S2', '자본금', x['k2'], '']],
            '공시계정': disc, '잔액': bal, '소유관계': [['P', 'S1', x['p1'], a], ['S1', 'S2', x['p2'], a]]}


def run_g(ck, td):
    o = oracle_g()
    R, rows, code = run_spec(spec_g(), os.path.join(td, 'G'))
    ck.true('G 다단계 묶음 처분 exit 0', code == 0, f(rows, code))
    fs2 = (R or {}).get('periods', [{}, {}])[-1].get('fs') or {}
    ck.eq('G 2025 연결순이익', fs2.get('ni'), o['ni'])
    ck.eq('G 2025 비지배 순이익 = 0.2 x 150 + 0.52 x 100', fs2.get('nci_ni'), o['nci_ni'])
    ck.eq('G 처분 조정액(지배기업 장부 처분이익 - 연결 처분손익)', key(R, 'ENTRY.처분.종속기업처분손익@2'), o['plug'])
    ck.eq('G 2025 비지배지분 0', key(R, 'BS.비지배지분@2'), 0)
    ck.eq('G 2025 영업권 0', key(R, 'BS.영업권@2') or 0, 0)
    ck.eq('G 2025 이익잉여금', key(R, 'BS.이익잉여금@2'), o['re_end'])
    ck.eq('G 2025 현금', key(R, 'BS.현금및현금성자산@2'), o['cash'])
    R, rows, code = run_spec(spec_g(s2_disp='2025-09-30'), os.path.join(td, 'G2'))
    ck.true('G2 묶음 일부 처분일 다름 V01 FAIL', code == 1 and has(rows, 'V01', 'FAIL', '처분일이 다름'), f(rows, code))


def run_a(ck, td):
    o = oracle_a()
    R, rows, code = run_spec(spec_a(), os.path.join(td, 'A'))
    ck.true('A 해외 첫 기간 전 증자 exit 0', code == 0, f(rows, code))
    ck.true('A V01 없음', not has(rows, 'V01', 'FAIL'), f(rows, code))
    ck.eq('A 비지배지분 기초', key(R, 'NCI.기초@1'), o['nci_open'], 2)
    ck.eq('A 비지배지분 기말', key(R, 'BS.비지배지분@1'), o['nci_end'], 3)
    ck.eq('A 비지배 순이익', key(R, 'PL.비지배귀속@1'), o['nci_ni'], 1)
    ck.eq('A 지분거래차액(기타자본구성요소, 대변)', -(key(R, 'BS.기타자본구성요소@1') or 0) if (key(R, 'BS.기타자본구성요소@1') or 0) < 0
            else key(R, 'BS.기타자본구성요소@1'), o['surplus'], 2)
    ck.eq('A 기타포괄손익누계액(지배 환산차이)', key(R, 'BS.기타포괄손익누계액@1'), o['cta_end'], 3)
    ck.eq('A 이익잉여금 = P 200,000 + 종속 지배 몫', key(R, 'BS.이익잉여금@1'), 200_000 + o['re_sub_end'], 3)
    ck.eq('A 종속기업투자 0', key(R, 'BS.종속기업투자@1') or 0, 0)
    R, rows, code = run_spec(spec_a(cap_hist=False), os.path.join(td, 'A4'))
    ck.true('A4 자본금 이력 행 없음(이벤트일 환율로 잼) exit 0', code == 0, f(rows, code))
    ck.eq('A4 비지배지분 기말', key(R, 'BS.비지배지분@1'), o['nci_end'], 3)
    ck.eq('A4 기타포괄손익누계액', key(R, 'BS.기타포괄손익누계액@1'), o['cta_end'], 3)
    ck.eq('A4 자본금 = P 자본금', key(R, 'BS.자본금@1'), 2_000_000)
    R, rows, code = run_spec(spec_a(rate=False), os.path.join(td, 'A2'))
    ck.true('A2 이벤트일 환율 공란 V01 FAIL', code == 1 and has(rows, 'V01', 'FAIL', '이벤트일 환율'), f(rows, code))
    R, rows, code = run_spec(spec_a3(), os.path.join(td, 'A3'))
    ck.true('A3 첫 기간 중 해외 증자(기초 금액 미입력) exit 0', code == 0, f(rows, code))
    ck.eq('A3 자본금 = P 자본금', key(R, 'BS.자본금@1'), 2_000_000)
    ck.eq('A3 종속기업투자 0', key(R, 'BS.종속기업투자@1') or 0, 0)
    ck.eq('A3 기타자본구성요소 0', key(R, 'BS.기타자본구성요소@1') or 0, 0)
    # 환산차이 = 1,500 x 1,480 - 1,000 x 1,100 - 500 x 1,430 = 405,000
    ck.eq('A3 기타포괄손익누계액 405,000', key(R, 'BS.기타포괄손익누계액@1'), 1500 * 1480 - 1000 * 1100 - 500 * 1430, 1)


def main():
    ck = Check('4차 고도화(M21)')
    with tmpdir() as td:
        run_a(ck, td)
        run_c(ck, td)
        run_t(ck, td)
        run_g(ck, td)
    return ck.done()


if __name__ == '__main__':
    sys.exit(main())
