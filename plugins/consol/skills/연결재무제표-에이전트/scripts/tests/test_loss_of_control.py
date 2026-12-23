# -*- coding: utf-8 -*-
"""지배력 상실 일부 처분과 잔여지분(U08, 지분변동 시트 지배력상실 행) 손계산 대조. 정답은 이 파일의 손계산 식(엔진 import 없음).

기본 자료(원, 국내, 세율 0, 마감전): P 가 S1 을 2024-01-01 에 1,000 에 80% 취득. S1 취득일 자본금 1,000(현금 200, 기타자산 800).
  영업권 = 1,000 - 0.8 x 1,000 = 200. 2024 S1 순이익 200(기타자산 증가). 2025-07-01 지배력 상실, 상실일까지 S1 순이익 100.
  상실일 S1 순자산 NA = 1,300, 비지배지분 = 0.2 x 1,300 = 260, 순자산 지배 몫 NA_p = 1,040, 영업권 GW = 200, 상실일 S1 현금 300.

  A 80% 전부 처분(1,100 현금): 지배력상실 행(잔여 0)과 회사 시트만 입력한 종전 경로의 결과가 같다.
      G_con = 1,100 - (1,040 + 200) = -140, G_sep = 1,100 - 1,000 = 100, 조정 = 100 - (-140) = 240
  B K-IFRS 30% 처분(600 현금), 잔여 50% 관계기업 공정가치 1,000, 지배기업 원가 장부 잔여 1,000 x 0.5/0.8 = 625
      G_con = 600 + 1,000 - 1,240 = 360, G_sep = 600 - (1,000 - 625) = 225, 조정 = 225 - 360 = -135
      처분 순현금(투자) = 600 - 300 = 300. 2026(3년차) 관계기업투자 시작 금액 1,000 이월, REVIEW
  C 일반기업회계기준 같은 거래: 잔여 = 1,240 x 0.5/0.8 = 775, G_con = 600 - 1,240 x 0.3/0.8 = 135, 조정 = 225 - 135 = 90
  D K-IFRS 잔여 FVOCI, FVPL: 처분손익 B 와 같고 계정만 다름. 비현금 대가(N)면 CF REVIEW
  E 해외종속(USD) 80% 에서 40% 처분(1,500 현금), 잔여 40%. 취득일 환율 10, 2024 평균 11 기말 12, 2025 평균 12.5, 처분일 환율 14
      S1 자본금 USD 100, 2024 순이익 USD 20, 상실일까지 USD 10. 상실일 순자산 원화 = 130 x 14 = 1,820
      S1 환산차이 = 1,820 - (1,000 + 20 x 11 + 10 x 12.5) = 475, 지배 몫 380, 영업권 USD 20 x 14 = 280(환산차이 80), CTA 지배 몫 460
      NA_p = 0.8 x 1,820 = 1,456, 기준 금액 1,456 + 280 = 1,736. 지배기업 장부 잔여 500, G_sep = 1,500 - 500 = 1,000
      K-IFRS(공정가치 1,000, CTA 전액 재분류): G_con = 1,500 + 1,000 - 1,736 + 460 = 1,224
      일반기업회계기준(CTA d/p = 0.5 재분류): G_con = 1,500 - 1,736 x 0.5 + 460 x 0.5 = 862, 잔여 868, CTA 잔여 230
  F 일반기업회계기준 지분법 장부 종속(영업권 10년 상각): 2024 지분법이익 = 160 - 20 = 140, 장부 1,140.
      2025-01-01 40% 처분(700), 잔여 40%. 지배기업 장부 처분이익 = 700 - 1,140 x 0.5 = 130, 잔여 장부 570(지분법적용투자주식)
      연결 G_con = 700 - (960 + 180) x 0.5 = 130(조정 0), 잔여 승계 570. 2026 지배기업 장부 지분법이익 40: 연결 잔여 610, REVIEW
  G 기중 상실 일할: B 와 같고 S1 2025 잔액 손익은 연간 200(매출액), 상실일 2025-07-01, w = 181/365
      상실일까지 손익 = r(200 x w), 비지배 = 200 + 40 + r(0.2 x 손익), G_con = 600 + 1,000 - (NA - 비지배 + 200)
  H 입력 결함 V01: 회사 시트 처분일 불일치, K-IFRS 공정가치 공란, 잔여 >= 처분 전
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check, run_engine  # noqa: E402
from _spec import run_spec, key, GAAP_KEY  # noqa: E402

GAAP = '일반기업회계기준'
INV = '종속기업투자'
GAIN = '종속기업투자처분이익'
DISP = '종속기업처분손익'


def rnd(x):
    return int(Decimal(str(x)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- 손계산 (기본 자료)
p, cost, NA_acq, GW = 0.8, 1000, 1000, 200
NI1, NI2 = 200, 100
NA = NA_acq + NI1 + NI2
NCI = (1 - p) * NA
NA_p = NA - NCI
BASE = NA_p + GW
A_C = 1100
A_Gcon = A_C - BASE
A_Gsep = A_C - cost
B_d, B_r, B_C, B_FV = 0.3, 0.5, 600, 1000
B_BR = cost * B_r / p
B_Gsep = B_C - (cost - B_BR)
B_Gcon = B_C + B_FV - BASE
C_TR = BASE * B_r / p
C_Gcon = B_C - BASE * B_d / p


def co_row(code, kind, share=1, acq=None, cost_=None, disp=None, disp_amt=None, disp_cash=None, retained=None, ccy='KRW', acq_rate=None,
           gw_life=None, basis=None):
    return [code, code, kind, ccy, 0, share, INV if kind == '종속' else None, acq, cost_, acq_rate, disp, disp_amt, None, disp_cash,
            'N', None, None, '', retained, gw_life, basis]


def loss_row(code, date, p_, r_, C, cash='Y', rate=None, w=None, gain=None, cls=None, fv=None, basis=None, acct_con=None, acct_sep=None,
             bv_sep=None):
    row = [code, date, '지배력상실', p_, r_, C, cash, None, rate, w, None, gain, ''] + [None] * 13
    return row + [cls, fv, basis, acct_con, acct_sep, bv_sep]


DISC = [['현금및현금성자산', '유동자산', 1, ''], ['기타자산', '비유동자산', 2, ''], [INV, '비유동자산', 3, ''], ['영업권', '비유동자산', 4, ''],
        ['관계기업투자', '비유동자산', 5, ''], ['지분법적용투자주식', '비유동자산', 5, ''], ['기타포괄손익-공정가치측정금융자산', '비유동자산', 6, ''],
        ['당기손익-공정가치측정금융자산', '유동자산', 7, ''], ['자본금', '자본금', 8, ''], ['이익잉여금', '이익잉여금', 9, ''],
        ['해외사업환산손익', '기타포괄손익누계액', 10, '재분류'], ['매출액', '매출액', 11, ''], [DISP, '기타수익', 12, ''],
        ['지분법이익', '기타수익', 13, '']]


def base_spec(gaap=None, k3=False, loss=None, s1_pl2=NI2, p_cash2=None, p_inv2=None, p_gain2=None, cf=True, retained_col=None,
              disp=None):
    """기본 자료 spec. loss = 지분변동 지배력상실 행(None 이면 회사 시트만)."""
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '기준일2': '2025-12-31',
          '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    if k3:
        st['기준일3'] = '2026-12-31'
    if gaap:
        st[GAAP_KEY] = gaap
    bal = [['P', '현금', '현금및현금성자산', '자산', 500, p_cash2] + ([p_cash2] if k3 else []),
           ['P', INV, INV, '자산', cost, p_inv2] + ([p_inv2] if k3 else []),
           ['P', '자본금', '자본금', '자본-기타', 1500, 1500] + ([1500] if k3 else []),
           ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0] + ([p_gain2] if k3 else []),
           ['P', GAIN, DISP, '수익', 0, p_gain2] + ([0] if k3 else []),
           ['S1', '현금', '현금및현금성자산', '자산', 200, 0] + ([0] if k3 else []),
           ['S1', '기타자산', '기타자산', '자산', 1000, 0] + ([0] if k3 else []),
           ['S1', '자본금', '자본금', '자본-기타', 1000, 0] + ([0] if k3 else []),
           ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0] + ([0] if k3 else []),
           ['S1', '매출액', '매출액', '수익', NI1, s1_pl2] + ([0] if k3 else [])]
    rows_cf = []
    if cf:
        rows_cf = [['P', 1, '기초현금', '', '기초현금', 1500, '', ''],
                   ['P', 1, '투자', '투자', '종속기업투자의 취득', -cost, '종속취득대가', 'S1'],
                   ['P', 2, '기초현금', '', '기초현금', 500, '', ''],
                   ['P', 2, '영업', '당기순이익', '당기순이익', p_gain2, '당기순이익', ''],
                   ['P', 2, '영업', '조정', '종속기업투자처분이익', -p_gain2, '', ''],
                   ['P', 2, '투자', '투자', '종속기업투자의 처분', p_cash2 - 500, '종속처분대가', 'S1'],
                   ['S1', 1, '기초현금', '', '기초현금', 200, '', ''],
                   ['S1', 1, '영업', '당기순이익', '당기순이익', NI1, '당기순이익', ''],
                   ['S1', 1, '영업', '자산부채변동', '기타자산의 증가', -NI1, '', ''],
                   ['S1', 2, '기초현금', '', '기초현금', 200, '', ''],
                   ['S1', 2, '영업', '당기순이익', '당기순이익', s1_pl2, '당기순이익', ''],
                   ['S1', 2, '영업', '자산부채변동', '기타자산의 감소', 300 - 200 - s1_pl2, '', '']]
        if k3:
            rows_cf += [['P', 3, '기초현금', '', '기초현금', p_cash2, '', '']]
    return {'설정': st, '회사': [co_row('P', '지배'),
                                co_row('S1', '종속', p, '2024-01-01', cost, disp, None if loss else A_C, 300, retained_col)],
            '취득시 자본': [['S1', '자본금', 1000, '']], '공시계정': DISC, '잔액': bal, 'CF': rows_cf,
            '지분변동': [loss] if loss else [], '개시자본': [[1, '자본금', 1500], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}


def entries(R, k, **f):
    return [e for e in R['periods'][k]['entries'] if all(e.get(a) == v for a, v in f.items())]


def plug_of(R, k=1):
    return sum(e['amt'] for e in entries(R, k, kind='처분', acct=DISP))


def v19_ok(rows, k=1):
    v = [r for r in rows if r['code'] == 'V19' and r['k'] == k and r['result'] in ('PASS', 'FAIL')]
    return bool(v) and all(r['result'] == 'PASS' for r in v), v


def cf_line(R, k, item):
    return sum(x['cons'] for x in R['periods'][k]['cf']['lines'] if x['item'] == item)


def main():
    C = Check('지배력 상실 일부 처분과 잔여지분')
    with tmpdir() as T:
        w = lambda n: os.path.join(T, n)  # noqa: E731
        # ---------------- A 전부 처분: 지배력상실 행(잔여 0) = 회사 시트 경로
        sA = base_spec(p_cash2=500 + A_C, p_inv2=0, p_gain2=A_Gsep, disp='2025-07-01')
        RA0, rows0, code0 = run_spec(sA, w('A0'))
        sA1 = base_spec(p_cash2=500 + A_C, p_inv2=0, p_gain2=A_Gsep, loss=loss_row('S1', '2025-07-01', p, 0, A_C))
        RA1, rows1, code1 = run_spec(sA1, w('A1'))
        C.true('A verify exit 0(종전·행 입력)', code0 == 0 and code1 == 0, f'{code0} {code1} ' + '; '.join(fails(rows1 or []))[:300])
        C.eq('A 종전 경로 조정 = G_sep - G_con', plug_of(RA0), A_Gsep - A_Gcon)
        C.eq('A 지배력상실 행 조정 동일', plug_of(RA1), A_Gsep - A_Gcon)
        C.true('A 연결 시산 전 계정 동일', RA0 and RA1 and all(abs(RA0['periods'][k]['cons'].get(a, 0) - RA1['periods'][k]['cons'].get(a, 0)) < 0.5
                                                       for k in (0, 1) for a in set(RA0['periods'][k]['cons']) | set(RA1['periods'][k]['cons'])))
        C.eq('A 연결순이익 동일', key(RA1, 'PL.연결순이익@2'), key(RA0, 'PL.연결순이익@2'))
        C.true('A V19 처분손익 식(전부 처분) PASS', v19_ok(rows1)[0], str(v19_ok(rows1)[1])[:200])
        # ---------------- B K-IFRS 30% 처분, 잔여 50% 관계기업 공정가치, 3년차 이월
        lB = loss_row('S1', '2025-07-01', p, B_r, B_C, cls='관계기업', fv=B_FV, gain=GAIN)
        sB = base_spec(k3=True, loss=lB, p_cash2=500 + B_C, p_inv2=B_BR, p_gain2=B_Gsep)
        inB = w('B_in')
        import consol_cases
        consol_cases.materialize(sB, inB)
        RB, rowsB, codeB = run_engine(inB, w('B'))
        C.true('B verify exit 0', codeB == 0, '; '.join(fails(rowsB))[:300])
        C.eq('B 조정(G_sep - G_con)', plug_of(RB), B_Gsep - B_Gcon)
        C.eq('B 연결 처분손익(공시 줄 = G_sep - 조정)', -RB['periods'][1]['cons'].get(GAIN, 0) - plug_of(RB), B_Gcon)
        C.eq('B 관계기업투자 = 공정가치', key(RB, 'BS.관계기업투자@2'), B_FV)
        C.eq('B 종속기업투자 연결 0', RB['periods'][1]['cons'].get(INV, 0), 0)
        C.eq('B 비지배지분 0', key(RB, 'BS.비지배지분@2'), 0)
        C.eq('B 연결순이익 = S1 손익 + G_con', key(RB, 'PL.연결순이익@2'), NI2 + B_Gcon)
        C.eq('B 비지배 순이익', key(RB, 'PL.비지배귀속@2'), (1 - p) * NI2)
        C.eq('B 처분 순현금(투자) = 600 - 300', cf_line(RB, 1, '종속기업 처분으로 인한 순현금흐름'), B_C - 300)
        C.eq('B 기말현금 = 1,100', RB['periods'][1]['cf']['closing'], 500 + B_C)
        C.true('B V19 처분손익·잔여 투자 PASS', v19_ok(rowsB)[0] and len(v19_ok(rowsB)[1]) == 2, str(v19_ok(rowsB)[1])[:300])
        C.true('B 관계기업 지분법 시작 금액 INFO', any('지분법 시작 금액' in r['name'] for r in rowsB))
        C.eq('B 3년차 관계기업투자 시작 금액 유지', key(RB, 'BS.관계기업투자@3'), B_FV)
        C.eq('B 3년차 종속기업투자 연결 0', RB['periods'][2]['cons'].get(INV, 0), 0)
        C.eq('B 3년차 이익잉여금 = 160 + 440', key(RB, 'BS.이익잉여금@3'), 0.8 * NI1 + NI2 + B_Gcon - (1 - p) * NI2)
        C.true('B 3년차 잔여지분 REVIEW', any(r['result'] == 'REVIEW' and r['k'] == 2 and '잔여지분' in r['name'] for r in rowsB))
        cj = json.load(open(os.path.join(w('B'), '연결이월_2025-12-31.json'), encoding='utf-8'))
        rt = cj['state']['subs']['S1'].get('retained') or {}
        C.true('B 이월 JSON 잔여지분 시작 금액', rt.get('start') == B_FV and rt.get('acct') == '관계기업투자', str(rt))
        # ---------------- C 일반기업회계기준 같은 거래
        sC = base_spec(gaap=GAAP, loss=lB[:27] + [None] + lB[28:], p_cash2=500 + B_C, p_inv2=B_BR, p_gain2=B_Gsep)
        RC, rowsC, codeC = run_spec(sC, w('C'))
        C.true('C verify exit 0', codeC == 0, str(codeC) + '; '.join(fails(rowsC or []))[:300])
        C.eq('C 조정(G_sep - G_con)', plug_of(RC), B_Gsep - C_Gcon)
        C.eq('C 지분법적용투자주식 = 장부금액 승계', key(RC, 'BS.지분법적용투자주식@2'), C_TR)
        C.eq('C 연결순이익', key(RC, 'PL.연결순이익@2'), NI2 + C_Gcon)
        C.true('C V19 PASS', v19_ok(rowsC)[0] and len(v19_ok(rowsC)[1]) >= 2, str([r['name'][-40:] for r in v19_ok(rowsC)[1]]))
        C.true('C 기타포괄손익 처분비율 해석 REVIEW', any(r['result'] == 'REVIEW' and 'loss_of_control_oci' in r['name'] for r in rowsC))
        # ---------------- D 잔여 FVOCI, FVPL, 비현금 대가
        for cls, acct in (('FVOCI', '기타포괄손익-공정가치측정금융자산'), ('FVPL', '당기손익-공정가치측정금융자산')):
            sD = base_spec(loss=loss_row('S1', '2025-07-01', p, B_r, B_C, cls=cls, fv=B_FV), p_cash2=500 + B_C, p_inv2=B_BR, p_gain2=B_Gsep)
            RD, rowsD, codeD = run_spec(sD, w('D' + cls))
            C.true(f'D {cls} verify exit 0', codeD == 0, '; '.join(fails(rowsD or []))[:300])
            C.eq(f'D {cls} 조정', plug_of(RD), B_Gsep - B_Gcon)
            C.eq(f'D {cls} {acct} = 공정가치', key(RD, f'BS.{acct}@2'), B_FV)
        sN = base_spec(loss=loss_row('S1', '2025-07-01', p, B_r, B_C, cash='N', cls='관계기업', fv=B_FV), p_cash2=500, p_inv2=B_BR,
                       p_gain2=B_Gsep, cf=False)
        sN['잔액'].append(['P', '미수금', '기타자산', '자산', 0, B_C])
        sN['CF'] = [r for r in base_spec(p_cash2=500, p_inv2=0, p_gain2=0)['CF'] if not (r[0] == 'P' and r[1] == 2 and r[2] == '투자')]
        sN['CF'] = [r if not (r[0] == 'P' and r[1] == 2 and r[4] in ('당기순이익', '종속기업투자처분이익'))
                    else r[:5] + [B_Gsep if r[4] == '당기순이익' else -B_Gsep] + r[6:] for r in sN['CF']]
        RN, rowsN, codeN = run_spec(sN, w('N'))
        C.true('D 비현금 대가 verify exit 0', codeN == 0, '; '.join(fails(rowsN or []))[:300])
        C.eq('D 비현금 대가 처분 순현금 = -300', cf_line(RN, 1, '종속기업 처분으로 인한 순현금흐름'), -300)
        C.true('D 비현금 대가 REVIEW', any(r['result'] == 'REVIEW' and '비현금' in r['name'] for r in rowsN))
        # ---------------- E 해외종속(USD) K-IFRS / 일반기업회계기준
        E_C, E_FV, E_rate = 1500, 1000, 14
        e_na = 130 * E_rate
        e_cta = (e_na - (1000 + 20 * 11 + 10 * 12.5)) * p + (20 * E_rate - 200)
        e_base = p * e_na + 20 * E_rate
        e_gsep = E_C - cost * 0.5
        e_gcon_i = E_C + E_FV - e_base + e_cta
        e_gcon_g = E_C - e_base * 0.5 + e_cta * 0.5
        for gaap, g_exp in ((None, e_gcon_i), (GAAP, e_gcon_g)):
            st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '기준일2': '2025-12-31',
                  '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
            if gaap:
                st[GAAP_KEY] = gaap
            sE = {'설정': st, '회사': [co_row('P', '지배'), co_row('S1', '종속', p, '2024-01-01', cost, ccy='USD', acq_rate=10, disp_cash=0)],
                  '취득시 자본': [['S1', '자본금', 100, '']], '공시계정': DISC,
                  '잔액': [['P', '현금', '현금및현금성자산', '자산', 500, 500 + E_C], ['P', INV, INV, '자산', cost, 500],
                          ['P', '자본금', '자본금', '자본-기타', 1500, 1500], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0],
                          ['P', GAIN, DISP, '수익', 0, e_gsep],
                          ['S1', '현금', '현금및현금성자산', '자산', 20, 0], ['S1', '기타자산', '기타자산', '자산', 100, 0],
                          ['S1', '자본금', '자본금', '자본-기타', 100, 0], ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0],
                          ['S1', '매출액', '매출액', '수익', 20, 10]],
                  '환율': [['USD', 1, 12, 11, None], ['USD', 2, 15, 12.5, None]],
                  '지분변동': [loss_row('S1', '2025-07-01', p, 0.4, E_C, rate=E_rate, cls='관계기업', fv=E_FV if not gaap else None)],
                  '개시자본': [[1, '자본금', 1500], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}
            RE_, rowsE, codeE = run_spec(sE, w('E' + str(bool(gaap))))
            tag = 'K-GAAP' if gaap else 'K-IFRS'
            C.true(f'E {tag} verify exit 0', codeE == 0, str(codeE) + '; '.join(fails(rowsE or []))[:300])
            C.eq(f'E {tag} 조정(G_sep - G_con)', plug_of(RE_), e_gsep - g_exp)
            C.eq(f'E {tag} 해외사업환산손익 기말', RE_ and -RE_['periods'][1]['cons'].get('해외사업환산손익', 0), 0 if not gaap else e_cta * 0.5)
            rec = sum(e['amt'] for e in entries(RE_, 1, kind='처분', acct='해외사업환산손익')) if RE_ else None
            C.eq(f'E {tag} CTA 재분류 금액', rec, e_cta * (0.5 if gaap else 1))
            C.true(f'E {tag} V19 PASS', v19_ok(rowsE or [])[0], str(v19_ok(rowsE or [])[1])[:300])
            if gaap:
                C.eq('E K-GAAP 잔여 승계', key(RE_, 'BS.지분법적용투자주식@2'), e_base * 0.5)
        # ---------------- F 일반기업회계기준 지분법 장부 종속, 다음 연도
        F_C = 700
        bookF = 0.8 * 1200 + 180
        F_gsep = F_C - bookF * 0.5
        F_BR = bookF * 0.5
        stF = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '기준일2': '2025-12-31', '기준일3': '2026-12-31',
               '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금', GAAP_KEY: GAAP}
        balF = [['P', '현금', '현금및현금성자산', '자산', 500, 500 + F_C, 500 + F_C], ['P', INV, INV, '자산', bookF, 0, 0],
                ['P', '지분법적용투자주식', '지분법적용투자주식', '자산', 0, F_BR, F_BR + 40],
                ['P', '자본금', '자본금', '자본-기타', 1500, 1500, 1500],
                ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 140, 140 + F_gsep],
                ['P', '지분법이익', '지분법이익', '수익', 140, 0, 40], ['P', GAIN, DISP, '수익', 0, F_gsep, 0],
                ['S1', '현금', '현금및현금성자산', '자산', 200, 0, 0], ['S1', '기타자산', '기타자산', '자산', 1000, 0, 0],
                ['S1', '자본금', '자본금', '자본-기타', 1000, 0, 0], ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0, 0],
                ['S1', '매출액', '매출액', '수익', NI1, 0, 0]]
        eqmF = [['S1', 1, bookF, cost, 0, 140, 0, 0, 0, 0, '지분법이익', None, None, ''],
                ['S1', 2, F_BR, cost, None, 0, None, 0, None, 0, '지분법이익', None, None, '처분 후 잔여']]
        sF = {'설정': stF, '회사': [co_row('P', '지배'), co_row('S1', '종속', p, '2024-01-01', cost, gw_life=10, basis='지분법')],
              '취득시 자본': [['S1', '자본금', 1000, '']], '공시계정': DISC, '잔액': balF, '지분법': eqmF,
              '지분변동': [loss_row('S1', '2025-01-01', p, 0.4, F_C, gain=GAIN, cls='관계기업', acct_sep='지분법적용투자주식')],
              '개시자본': [[1, '자본금', 1500], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}
        RF, rowsF, codeF = run_spec(sF, w('F'))
        C.true('F verify exit 0', codeF == 0, str(codeF) + '; '.join(fails(rowsF or []))[:300])
        C.eq('F 조정 0(지배기업 지분법 장부 = 연결)', plug_of(RF), F_gsep - (F_C - bookF * 0.5))
        C.eq('F 잔여 승계 = 570', key(RF, 'BS.지분법적용투자주식@2'), F_BR)
        C.eq('F 연결순이익 2025 = 130', key(RF, 'PL.연결순이익@2'), F_C - bookF * 0.5)
        C.true('F V19 PASS', v19_ok(rowsF or [])[0], str(v19_ok(rowsF or [])[1])[:300])
        C.eq('F 2026 연결 잔여 = 지배기업 지분법 장부 610', key(RF, 'BS.지분법적용투자주식@3'), F_BR + 40)
        C.true('F 2026 잔여지분 REVIEW', any(r['result'] == 'REVIEW' and r['k'] == 2 and '잔여지분' in r['name'] for r in rowsF or []))
        # ---------------- G 기중 상실 일할
        wG = 181 / 365
        ni_g = rnd(200 * wG)
        nci_g = 200 + 40 + rnd(0.2 * ni_g)
        na_g = 1200 + ni_g
        G_gcon = B_C + B_FV - (na_g - nci_g + GW)
        lG = loss_row('S1', '2025-07-01', p, B_r, B_C, cls='관계기업', fv=B_FV, basis='일할')
        sG = base_spec(loss=lG, s1_pl2=200, p_cash2=500 + B_C, p_inv2=B_BR, p_gain2=B_Gsep, cf=False)
        RG, rowsG, codeG = run_spec(sG, w('G'))
        C.true('G verify exit 0', codeG == 0, str(codeG) + '; '.join(fails(rowsG or []))[:300])
        C.eq('G 상실일까지 손익 = 연간 x 일할', RG and RG['periods'][1]['tr']['S1']['ni'], ni_g)
        C.eq('G 조정', plug_of(RG), B_Gsep - G_gcon)
        C.true('G 일할 REVIEW', any(r['result'] == 'REVIEW' and '일할' in r['name'] for r in rowsG or []))
        # ---------------- H 입력 결함
        bad = [('처분일 불일치', base_spec(loss=lB, disp='2025-06-30', p_cash2=1100, p_inv2=B_BR, p_gain2=B_Gsep), '회사 시트 처분일'),
               ('공정가치 공란', base_spec(loss=lB[:27] + [None] + lB[28:], p_cash2=1100, p_inv2=B_BR, p_gain2=B_Gsep), '공정가치 필수'),
               ('잔여 >= 처분 전', base_spec(loss=loss_row('S1', '2025-07-01', p, 0.8, B_C, cls='관계기업', fv=B_FV), p_cash2=1100,
                                         p_inv2=B_BR, p_gain2=B_Gsep), '지분율(후, 잔여)')]
        for name, sp, frag in bad:
            R_, rows_, code_ = run_spec(sp, w('H' + name))
            C.true(f'H {name} V01', R_ is not None and code_ == 1 and any(frag in e for e in R_['errors']), str(R_ and R_['errors'])[:200])
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
