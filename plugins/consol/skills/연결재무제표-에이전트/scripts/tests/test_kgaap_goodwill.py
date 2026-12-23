# -*- coding: utf-8 -*-
"""일반기업회계기준 영업권 상각(U03)과 V17 영업권 롤포워드.

사례 (원, 국내, 세율 20%)
  P 가 S 를 2025-04-10 에 1,000M 에 80% 취득. 취득일 자본 자본금 500M, 이익잉여금 250M. PPA 없음
  S 순이익 2025(취득 후) 100M, 2026 120M. 영업권 내용연수 5년(60개월)
  월할: 2025 은 4월부터 12월(9개월), 2026 은 12개월. 연할: 2025 도 12개월
정답은 아래 손계산 식으로 낸다(엔진 모듈 계산 없이).
  1. 월할 2개년: 상각비, 영업권 잔액, 연결순이익 = K-IFRS 순이익 - 상각비, 비지배지분 불변, V17 PASS
  2. 연할: 2025 상각 12개월
  3. K-IFRS 같은 입력(내용연수 입력 포함): 상각 없음, 연결 금액 불변
  4. 이월: 2026 단독 실행 + 2025 이월 JSON = 2개년 2차 연도. 구 이월 JSON(K-IFRS 실행, 상각 누계 없음)이면 개시분개로 따라잡아 영업권 잔액 같음
  5. 손상(수기조정 대변 영업권): 이후 상각은 잔액 / 남은 개월. 환입(차변 영업권)은 V01
  6. 처분(2026-06-30): 영업권 처분액 = 상각 후 잔액, 두 기준 순이익 차이 = 2025 상각비
  7. 해외종속(합성 P_S1_S2, S2 USD): 기능통화 상각 후 마감환율 환산, verify exit 0(V09 환산차이, V17)
"""
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
from decimal import Decimal, ROUND_HALF_UP

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, SKILL, Check, fill, fails, run_engine, set_company, set_settings, tmpdir, consol_io  # noqa: E402

import openpyxl  # noqa: E402

D = dt.date
GAAP, IFRS = '일반기업회계기준', ''
STD_KEY = '적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'
LIFE_COL = 20


def hr(x):
    return int(Decimal(repr(float(x))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- 가정값과 손계산
p, cost = 0.8, 1000 * M
NA_acq = 750 * M
GW = cost - p * NA_acq                     # 400M
LIFE_Y = 5
LIFE_M = LIFE_Y * 12
MON1_MONTHLY = 12 - 4 + 1                  # 2025-04-10 취득: 4월(10일 <= 15일 포함) ~ 12월
MON1_YEARLY = 12
AM1, AM2 = GW * MON1_MONTHLY / LIFE_M, GW * 12 / LIFE_M     # 60M, 80M
NI_S = {1: 100 * M, 2: 120 * M}
NI_P = {1: 200 * M, 2: 300 * M}
NCI = {k: hr((1 - p) * NI_S[k]) for k in (1, 2)}
IMP = 20 * M
AM2_IMP = hr((GW - AM1 - IMP) * 12 / (LIFE_M - MON1_MONTHLY))
PROCEEDS, NI_S_DISP = 1200 * M, 60 * M     # 2026-06-30 처분, 처분일까지 순이익
MON_DISP = 6
GW_DISP = GW - GW * (MON1_MONTHLY + MON_DISP) / LIFE_M       # 처분 직전 영업권(상각 후) 300M


def build(folder, std=GAAP, years=(1, 2), life=LIFE_Y, disposal=False, manual=None):
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    dates = {1: D(2025, 12, 31), 2: D(2026, 12, 31)}
    st = {'연결실체명': 'P 연결(영업권 상각 합성)', '지배기업 회사코드': 'P', STD_KEY: std}
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = dates[y]
    set_settings(pth('00_연결구조.xlsx'), st)
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    srow = ['S', '종속 S', '종속', 'KRW', 0.2, p, '종속기업투자', D(2025, 4, 10), cost, None, None, None, None, None, 'N',
            None, None, '', None, life]
    if disposal:
        srow[10], srow[11], srow[13] = D(2026, 6, 30), PROCEEDS, 910 * M
    fill(wb['회사'], [['P', '지배 P', '지배', 'KRW', 0.2, 1] + [None] * 12, srow])
    fill(wb['취득시 자본'], [('S', '자본금', 500 * M, ''), ('S', '미처분이익잉여금', 250 * M, '')])
    fill(wb['공시계정'], [('현금및현금성자산', '유동자산', 1, ''), ('영업권', '비유동자산', 2, ''), ('종속기업투자', '비유동자산', 3, ''),
                       ('자본금', '자본금', 4, ''), ('이익잉여금', '이익잉여금', 5, ''), ('매출액', '매출액', 20, ''),
                       ('매출원가', '매출원가', 21, ''), ('기타수익', '기타수익', 22, ''), ('기타비용', '기타비용', 23, '')])
    wb.save(pth('00_연결구조.xlsx'))
    gain = PROCEEDS - cost if disposal else 0
    P2_ni = NI_P[2] + gain
    bal = {  # (회사, 계정, 공시계정, 유형): {연도: 금액}
        ('P', '현금', '현금및현금성자산', '자산'): {1: 2000 * M, 2: 2300 * M + (PROCEEDS if disposal else 0)},
        ('P', '종속기업투자', '종속기업투자', '자산'): {1: cost, 2: 0 if disposal else cost},
        ('P', '자본금', '자본금', '자본-기타'): {1: 2500 * M, 2: 2500 * M},
        ('P', '미처분이익잉여금', '이익잉여금', '자본-이익잉여금'): {1: 300 * M, 2: 500 * M},
        ('P', '매출', '매출액', '수익'): {1: 1000 * M, 2: 1000 * M},
        ('P', '매출원가', '매출원가', '비용'): {1: 800 * M, 2: 700 * M},
        ('P', '종속기업투자처분이익', '기타수익', '수익'): {1: 0, 2: gain},
        ('S', '현금', '현금및현금성자산', '자산'): {1: 850 * M, 2: 0 if disposal else 970 * M},
        ('S', '자본금', '자본금', '자본-기타'): {1: 500 * M, 2: 0 if disposal else 500 * M},
        ('S', '미처분이익잉여금', '이익잉여금', '자본-이익잉여금'): {1: 250 * M, 2: 0 if disposal else 350 * M},
        ('S', '매출', '매출액', '수익'): {1: 400 * M, 2: 250 * M if disposal else 500 * M},
        ('S', '매출원가', '매출원가', '비용'): {1: 300 * M, 2: 190 * M if disposal else 380 * M},
    }
    rows = [list(k) + [v.get(y, 0) for y in years] for k, v in bal.items()]
    cf = []
    for i, y in enumerate(years, 1):
        if y == 1:
            cf += [('P', i, '기초현금', '', '기초현금', 2800 * M, '', ''), ('P', i, '영업', '당기순이익', '당기순이익', NI_P[1], '당기순이익', ''),
                   ('P', i, '투자', '투자', '종속기업투자의 취득', -cost, '종속취득대가', 'S'),
                   ('S', i, '기초현금', '', '기초현금', 750 * M, '', ''), ('S', i, '영업', '당기순이익', '당기순이익', NI_S[1], '당기순이익', '')]
        else:
            cf += [('P', i, '기초현금', '', '기초현금', 2000 * M, '', ''), ('P', i, '영업', '당기순이익', '당기순이익', P2_ni, '당기순이익', ''),
                   ('S', i, '기초현금', '', '기초현금', 850 * M, '', '')]
            if disposal:
                cf += [('P', i, '영업', '조정', '종속기업투자처분이익', -gain, '', ''),
                       ('P', i, '투자', '투자', '종속기업투자의 처분', PROCEEDS, '종속처분대가', 'S'),
                       ('S', i, '영업', '당기순이익', '당기순이익', NI_S_DISP, '당기순이익', '')]
            else:
                cf += [('S', i, '영업', '당기순이익', '당기순이익', NI_S[2], '당기순이익', '')]
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], rows)
    fill(wb['CF'], cf)
    wb.save(pth('01_회사별.xlsx'))
    if manual:
        wb = openpyxl.load_workbook(pth('06_수기조정.xlsx'))
        fill(wb['수기조정'], manual)
        wb.save(pth('06_수기조정.xlsx'))
    return folder


def set_policy_param(folder, name, value):
    p_ = os.path.join(folder, '00_연결구조.xlsx')
    wb = openpyxl.load_workbook(p_)
    ws = wb['정책']
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == name:
            ws.cell(r, 6).value = value
    wb.save(p_)


def gw_close(P):
    return P['cons'].get('영업권', 0)


def amort(P, sec='당기'):
    return sum(e['amt'] for e in P['entries'] if e['kind'] == '영업권상각' and e['acct'] == '영업권상각비' and e['sec'] == sec)


def v17(rows, result=None):
    return [r for r in rows if r['code'] == 'V17' and (result is None or r['result'] == result)]


def main():
    C = Check('일반기업회계기준 영업권 상각')
    with tmpdir() as T:
        # 1. 월할 2개년
        Rg, rows, code = run_engine(build(os.path.join(T, 'g')), os.path.join(T, 'wg'))
        C.true('월할 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        Ri, rows_i, code_i = run_engine(build(os.path.join(T, 'i'), std=IFRS), os.path.join(T, 'wi'))
        C.true('K-IFRS verify exit 0', code_i == 0, '; '.join(fails(rows_i))[:300])
        g1, g2 = Rg['periods']
        i1, i2 = Ri['periods']
        C.eq('2025 상각비 = 400M x 9/60', amort(g1), AM1, tol=0)
        C.eq('2026 상각비 = 400M x 12/60', amort(g2), AM2, tol=0)
        C.eq('2025 영업권 = 400M - 60M', gw_close(g1), GW - AM1, tol=0)
        C.eq('2026 영업권 = 400M - 140M', gw_close(g2), GW - AM1 - AM2, tol=0)
        C.eq('2026 개시 영업권 상각 누계 이월(이익잉여금)', sum(e['amt'] for e in g2['entries'] if e['kind'] == '영업권상각'
                                                    and e['sec'] == '개시' and e['acct'] == '미처분이익잉여금'), AM1, tol=0)
        for k, (G, I) in enumerate(((g1, i1), (g2, i2)), 1):
            am = AM1 if k == 1 else AM2
            C.eq(f'{k}차 연결순이익 = K-IFRS - 상각비', G['fs']['ni'], I['fs']['ni'] - am, tol=0)
            C.eq(f'{k}차 연결순이익 손계산', G['fs']['ni'], NI_P[k] + NI_S[k] - am, tol=0)
            C.eq(f'{k}차 비지배순이익 불변(상각비 전액 지배)', G['fs']['nci_ni'], NCI[k], tol=0)
            C.eq(f'{k}차 비지배지분 불변', G['fs']['nci']['close'], I['fs']['nci']['close'], tol=0)
            cfl = next(x for x in G['cf']['lines'] if x['item'] == '영업권상각비')
            C.eq(f'{k}차 현금흐름 영업권상각비 손익조정(비현금) 줄', cfl['cons'], am, tol=0)
        C.true('V17 행 있음, 모두 PASS', len(v17(rows)) >= 4 and not [r for r in v17(rows) if r['result'] != 'PASS'],
               str([(r['name'], r['value'], r['result']) for r in v17(rows)])[:300])
        C.true('K-IFRS 상각 분개 없음, V17 행 없음', not any(e['kind'] == '영업권상각' for P in Ri['periods'] for e in P['entries'])
               and not v17(rows_i))
        C.eq('K-IFRS 영업권 불변', gw_close(i2), GW, tol=0)
        C.true('K-IFRS 내용연수 입력은 INFO(쓰지 않음)', any(r['code'] == 'P' and r['result'] == 'INFO' and '쓰지 않음' in r['name']
                                                    for r in rows_i))
        cj = json.load(open(os.path.join(T, 'wg', '연결이월_2025-12-31.json'), encoding='utf-8'))
        C.eq('일반기준 이월 JSON 에 영업권 상각 누계 개월', cj['state']['subs']['S']['led'].get('gw_am_m'), MON1_MONTHLY, tol=0)
        cj = json.load(open(os.path.join(T, 'wi', '연결이월_2025-12-31.json'), encoding='utf-8'))
        C.true('K-IFRS 이월 JSON 에는 상각 키 없음', 'gw_am_m' not in cj['state']['subs']['S']['led'])

        # 2. 연할
        f = build(os.path.join(T, 'y'))
        set_policy_param(f, 'goodwill_amortization_proration', '연할')
        R, rows_y, code = run_engine(f, os.path.join(T, 'wy'))
        C.true('연할 verify exit 0', code == 0, '; '.join(fails(rows_y))[:300])
        C.eq('연할 2025 상각비 = 400M x 12/60', amort(R['periods'][0]), GW * MON1_YEARLY / LIFE_M, tol=0)
        C.eq('연할 2026 영업권 = 400M x (1 - 24/60)', gw_close(R['periods'][1]), GW * (1 - 24 / LIFE_M), tol=0)
        C.true('연할 V17 PASS', v17(rows_y) and not [r for r in v17(rows_y) if r['result'] != 'PASS'])
        f = build(os.path.join(T, 'yb'))
        set_policy_param(f, 'goodwill_amortization_proration', '분기')
        R, rows_b, code = run_engine(f, os.path.join(T, 'wyb'))
        C.true('상각 기간 기준 규약 밖 V01', code == 1 and any(r['code'] == 'V01' and 'proration' in r['note'] for r in rows_b))

        # 3. 내용연수 미입력: 상각 없음, REVIEW
        R, rows_n, code = run_engine(build(os.path.join(T, 'n'), life=None), os.path.join(T, 'wn'))
        C.true('내용연수 미입력 exit 0, 상각 없음', code == 0 and not any(e['kind'] == '영업권상각' for P in R['periods'] for e in P['entries']))
        C.true('내용연수 미입력 REVIEW', any(r['code'] == 'P' and r['result'] == 'REVIEW' and 'goodwill_useful_life_years' in r['name']
                                         for r in rows_n))
        C.eq('내용연수 미입력 연결 금액 = K-IFRS', R['periods'][1]['fs']['ni'], i2['fs']['ni'], tol=0)

        # 4. 이월
        f = build(os.path.join(T, 'c2'), years=(2,))
        shutil.copy(os.path.join(T, 'wg', '연결이월_2025-12-31.json'), os.path.join(f, '04_전기연결'))
        R, rows_c, code = run_engine(f, os.path.join(T, 'wc2'))
        C.true('이월 단독 verify exit 0', code == 0, '; '.join(fails(rows_c))[:300])
        c2 = R['periods'][0]
        dif = [a for a in set(c2['cons']) | set(g2['cons']) if c2['cons'].get(a, 0) != g2['cons'].get(a, 0)]
        C.true('이월 단독 = 2개년 2차 연도(연결 시산)', not dif, str(dif[:5]))
        C.eq('이월 단독 순이익 = 2개년', c2['fs']['ni'], g2['fs']['ni'], tol=0)
        f = build(os.path.join(T, 'c3'), years=(2,))
        shutil.copy(os.path.join(T, 'wi', '연결이월_2025-12-31.json'), os.path.join(f, '04_전기연결'))
        R, rows_o, code = run_engine(f, os.path.join(T, 'wc3'))
        c3 = R['periods'][0]
        C.true('구 이월 JSON(상각 누계 없음) verify exit 0', code == 0, '; '.join(fails(rows_o))[:300])
        C.eq('구 이월 JSON 개시 따라잡기 = 2025 상각', -sum(e['amt'] for e in c3['entries'] if e['kind'] == '영업권상각'
                                                    and e['sec'] == '개시' and e['acct'] == '영업권'), AM1, tol=0)
        C.eq('구 이월 JSON 영업권 = 2개년', gw_close(c3), gw_close(g2), tol=0)
        C.true('구 이월 JSON 가정 행', any(a[0] == '영업권 상각' for a in R['assumptions']))

        # 5. 손상, 환입 금지
        man = [(1, 'S', '', '영업권 손상', '영업권손상차손', '비용', IMP, None, ''), (1, 'S', '', '영업권 손상', '영업권', '', None, IMP, '')]
        R, rows_m, code = run_engine(build(os.path.join(T, 'm'), manual=man), os.path.join(T, 'wm'))
        C.true('손상 verify exit 0', code == 0, '; '.join(fails(rows_m))[:300])
        m1, m2 = R['periods']
        C.eq('손상 후 2026 상각비 = (400 - 60 - 20)M x 12/51', amort(m2), AM2_IMP, tol=0)
        C.eq('손상 후 2026 영업권', gw_close(m2), GW - AM1 - IMP - AM2_IMP, tol=0)
        r = [x for x in v17(rows_m) if '롤포워드' in x['name']]
        C.true('손상 V17 롤포워드 PASS', r and all(x['result'] == 'PASS' for x in r))
        g = m1['info']['S']['gw']
        C.eq('V17 원천 손상 = 20M', g['imp'], IMP, tol=0)
        man_bad = man + [(2, 'S', '', '영업권 손상 환입', '영업권', '', IMP, None, ''), (2, 'S', '', '영업권 손상 환입', '영업권손상차손', '', None, IMP, '')]
        R, rows_r, code = run_engine(build(os.path.join(T, 'r'), manual=man_bad), os.path.join(T, 'wr'))
        C.true('손상 환입 V01', code == 1 and any(r['code'] == 'V01' and '환입' in r['note'] for r in rows_r))

        # 6. 처분
        Rd, rows_d, code = run_engine(build(os.path.join(T, 'd'), disposal=True), os.path.join(T, 'wd'))
        C.true('처분 verify exit 0', code == 0, '; '.join(fails(rows_d))[:300])
        Rdi, rows_di, code = run_engine(build(os.path.join(T, 'di'), std=IFRS, disposal=True), os.path.join(T, 'wdi'))
        d2, di2 = Rd['periods'][1], Rdi['periods'][1]
        C.eq('처분 연도 상각비 6개월', amort(d2), GW * MON_DISP / LIFE_M, tol=0)
        C.eq('처분 영업권 제거액 = 상각 후 잔액', -sum(e['amt'] for e in d2['entries'] if e['sec'] == '처분' and e['acct'] == '영업권'), GW_DISP, tol=0)
        C.eq('처분 후 영업권 0', gw_close(d2), 0, tol=0)
        NA_disp = NA_acq + NI_S[1] + NI_S_DISP
        G_con = PROCEEDS - (p * NA_disp + GW_DISP)
        C.eq('처분 연도 연결순이익 손계산', d2['fs']['ni'], NI_P[2] + NI_S_DISP - GW * MON_DISP / LIFE_M + G_con, tol=0)
        C.eq('처분 연도 두 기준 순이익 차이 = 2025 상각비', d2['fs']['ni'] - di2['fs']['ni'], AM1, tol=0)
        C.true('처분 V17 PASS', v17(rows_d) and not [r for r in v17(rows_d) if r['result'] != 'PASS'],
               str([(r['name'], r['value']) for r in v17(rows_d) if r['result'] != 'PASS'])[:300])

        # 7. 해외종속 (합성 P_S1_S2)
        case = os.path.join(SKILL, 'cases', '합성_P_S1_S2')
        f = os.path.join(T, 'syn')
        subprocess.run([sys.executable, os.path.join(case, 'build_case.py'), f], capture_output=True,
                       env=dict(os.environ, PYTHONDONTWRITEBYTECODE='1'))
        set_settings(os.path.join(f, '00_연결구조.xlsx'), {STD_KEY: GAAP})
        set_company(os.path.join(f, '00_연결구조.xlsx'), 'S1', LIFE_COL, 10)
        set_company(os.path.join(f, '00_연결구조.xlsx'), 'S2', LIFE_COL, 5)
        R, rows_s, code = run_engine(f, os.path.join(T, 'wsyn'))
        C.true('합성 해외종속 상각 verify exit 0(V09·V17)', code == 0, '; '.join(fails(rows_s))[:300])
        gw_fc = 1505.4 * M / 1300 - 0.6 * (1_500_000 + 300_000 * (1 - 0.21))   # USD 115,800
        s1, s2 = R['periods']
        for P, cum, rc in ((s1, 6, 1400), (s2, 18, 1450)):
            book = sum(e['amt'] for e in P['entries'] if e['blk'] == 'S2' and e['acct'] == '영업권')
            C.eq(f'{P["label"]} S2 영업권 = USD {gw_fc:,.0f} x (1 - {cum}/60) x {rc}', book, hr(gw_fc * (1 - cum / 60) * rc), tol=1)
        C.eq('S2 2025 상각비 = USD 115,800 x 6/60 x 평균 1,350', sum(e['amt'] for e in s1['entries'] if e['blk'] == 'S2'
                                                               and e['acct'] == '영업권상각비'), hr(gw_fc * 6 / 60 * 1350), tol=0)
        C.true('합성 V17 PASS', v17(rows_s) and not [r for r in v17(rows_s) if r['result'] != 'PASS'],
               str([(r['name'], r['value']) for r in v17(rows_s) if r['result'] != 'PASS'])[:300])
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
