# -*- coding: utf-8 -*-
"""단계취득(U14, consol_events.step_acquisition) 손계산 대조. 정답은 이 파일의 손계산 식(엔진 import 없음). 금액 단위 M.

기본 자료: 지배 P(KRW), 종속 S. S 취득일 자본: 자본금 100, 이익잉여금 200(순자산 300). 지배력 획득 지분율 60%, 비지배 40%.
S 취득 후 순이익: 2024 50, 2025 40. 공정가치 차액 없음, 세율 0.

  A K-IFRS 관계기업(원가 장부) 20% 에서 60%(2024-07-01, 추가 대가 130 현금)
     별도 원가 50, 연결 기초 누적 지분법 조정 10, 기타포괄손익 기초 4(재분류 대상), 취득일 전 지분법손익 6, OCI 1, 수취배당 2
     연결상 장부금액 = 50 + 10 + 4 + 6 + 1 - 2 = 69, 공정가치 80: 재측정이익 11, OCI 재분류 5, 단계취득 손익 16
     영업권 = 80 + 130 + 0.4 x 300 - 300 = 30
  A2 2개년 = 2025 이월 단독 실행
  B 일반기업회계기준 관계기업, 지배기업 지분법 장부(재측정을 장부에 반영, 취득원가 210): 연결 재측정 0, 영업권 30 의 5년 상각
     B2 같은 거래에서 지배기업 장부가 재측정하지 않음(취득원가 194): 연결 재측정 16, 연결 금액은 B 와 같고 V15 REVIEW
  C K-IFRS FVOCI 15% 에서 60%(2024-01-01, 140): 장부 45, 공정가치 48, 재측정 3 은 기타포괄손익, 누계 18 이익잉여금 대체
     C2 일반기업회계기준(매도가능증권): 재측정 3 과 누계 15 재분류 모두 당기손익 18. C3 K-IFRS 기본(유지)
  D K-IFRS FVPL 10% 에서 60%(160): 장부 28, 공정가치 33, 재측정 5 당기손익, 영업권 13
  E 해외종속(USD) A 와 같은 단계취득(2024-01-01): 영업권 30 원화(3만 USD) 기말환율 1,100 재환산
  G 단계취득 다음 연도 추가취득 60% 에서 80%(2025-01-01, 90): 비지배 조정 0.2 x 350, 차액 20
  H 입력 결함 V01(지분율 불일치, 공정가치 공란, FVPL 기타포괄손익), 이벤트일 불일치 REVIEW
"""
import datetime as dt
import glob
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402

from _util import M, tmpdir, run_engine, fails, Check, fill, set_settings, set_company, consol_io  # noqa: E402
from _case_small import render_gate  # noqa: E402

D = dt.date
G_STD = '일반기업회계기준'
INV = '종속기업투자'
GAIN = '단계취득재측정손익'
EQOCI = '지분법자본변동'
FVOCI = 'FVOCI평가손익'
ACC_I = '지분거래차액'
DATES = {1: D(2024, 12, 31), 2: D(2025, 12, 31)}
NCOL = 26


def step_row(date, p0, C, cls, fv, bv=None, re_open=None, pl_cur=None, div_cur=None, oci_acct=None, oci_open=None, oci_cur=None,
             treat=None, p1=0.6, cash='Y'):
    r = ['S', date, '단계취득', p0, p1, C, cash, None, None, None, None, None, '',
         cls, fv, bv, re_open, pl_cur, div_cur, oci_acct, oci_open, oci_cur, treat, None, None, None]
    assert len(r) == NCOL
    return r


def build(folder, spec):
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    years = spec.get('years', (1, 2))
    usd = spec.get('usd')
    u = 1000 if usd else M
    acq = spec.get('acq', D(2024, 1, 1))
    st = {'연결실체명': 'P 연결(단계취득 합성)', '지배기업 회사코드': 'P', '이익잉여금 계정': '이익잉여금'}
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = DATES[y]
    if spec.get('std'):
        st['적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'] = spec['std']
    set_settings(pth('00_연결구조.xlsx'), st)
    kno = {y: i for i, y in enumerate(years, 1)}
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    fill(wb['회사'], [
        ('P', '지배 P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
        ('S', '종속 S', '종속', 'USD' if usd else 'KRW', 0, spec.get('p', 0.6), INV, acq, spec['cost'], usd['acq'] if usd else None,
         None, None, None, None, 'N', None, None, ''),
    ])
    fill(wb['취득시 자본'], [('S', '자본금', 100 * u, ''), ('S', '이익잉여금', 200 * u, '')])
    fill(wb['공시계정'], [
        ('현금및현금성자산', '유동자산', 1, ''), ('유형자산', '비유동자산', 3, ''), ('영업권', '비유동자산', 4, ''),
        (INV, '비유동자산', 5, ''), ('자본금', '자본금', 6, ''), ('자본조정', '자본조정', 8, ''),
        ('기타포괄손익누계액', '기타포괄손익누계액', 9, '재분류'), (EQOCI, '기타포괄손익누계액', 10, '재분류'),
        (FVOCI, '기타포괄손익누계액', 11, '비재분류'), ('이익잉여금', '이익잉여금', 12, ''),
        ('매출액', '매출액', 13, ''), ('매출원가', '매출원가', 14, ''), ('기타수익', '기타수익', 15, ''), ('지분법손익', '지분법손익', 16, '')])
    rows = list(spec.get('events', []))
    if spec.get('step'):
        rows = [spec['step']] + rows
    fill(wb['지분변동'], rows)
    if spec.get('eqm'):
        fill(wb['지분법'], spec['eqm'])
    wb.save(pth('00_연결구조.xlsx'))
    if spec.get('gw_life'):
        set_company(pth('00_연결구조.xlsx'), 'S', 20, spec['gw_life'])
    if spec.get('eqm'):
        set_company(pth('00_연결구조.xlsx'), 'S', 21, '지분법')
    # S: 취득일 현금 150, 유형자산 150. 순이익 2024 50(취득 후), 2025 40
    s_ni = {1: 50 * u, 2: 40 * u}
    S, cash, re_pre = {}, 150 * u, 200 * u
    for y in (1, 2):
        cash += s_ni[y]
        S[y] = dict(cash=cash, re=re_pre, sales=2 * s_ni[y], cogs=s_ni[y])
        re_pre += s_ni[y]
    # P: 자본금 600, 기초 이익잉여금(마감전) p_re[y], 그 밖 잔액 p_rows, 현금 = 대차 차액
    SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
    prow = [('자본금', '자본금', '자본-기타', {1: 600 * M, 2: 600 * M}), ('이익잉여금', '이익잉여금', '자본-이익잉여금', spec['p_re'])]
    prow += [(a, disc, t, v) for a, (t, disc, v) in spec['p_rows'].items()]
    pcash = {y: -sum(SIGN[t] * v.get(y, 0) for _, _, t, v in prow) for y in (1, 2)}
    col = lambda f: tuple(f(y) for y in years)
    bal = [('P', '현금', '현금및현금성자산', '자산') + col(lambda y: pcash[y])]
    bal += [('P', a, disc, t) + col(lambda y, v=v: v.get(y, 0)) for a, disc, t, v in prow]
    bal += [('S', '현금', '현금및현금성자산', '자산') + col(lambda y: S[y]['cash']),
            ('S', '유형자산', '유형자산', '자산') + col(lambda y: 150 * u),
            ('S', '자본금', '자본금', '자본-기타') + col(lambda y: 100 * u),
            ('S', '이익잉여금', '이익잉여금', '자본-이익잉여금') + col(lambda y: S[y]['re']),
            ('S', '매출', '매출액', '수익') + col(lambda y: S[y]['sales']),
            ('S', '매출원가', '매출원가', '비용') + col(lambda y: S[y]['cogs'])]
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], bal)
    cf = []
    for y in years:
        k = kno[y]
        flows = spec['p_cf'][y]
        cf.append(('P', k, '기초현금', '', '기초현금', pcash[y] - sum(f[3] for f in flows), '', ''))
        cf += [('P', k) + tuple(f) for f in flows]
        cf.append(('S', k, '기초현금', '', '기초현금', 150 * u if y == 1 else S[1]['cash'], '', ''))
        cf.append(('S', k, '영업', '당기순이익', '당기순이익', s_ni[y], '당기순이익', ''))
    if years == (1, 2):
        assert pcash[1] == pcash[2] - sum(f[3] for f in spec['p_cf'][2]), '합성 자료: P 2025 기초현금 = 2024 기말'
    fill(wb['CF'], cf)
    wb.save(pth('01_회사별.xlsx'))
    if usd:
        wb = openpyxl.load_workbook(pth('05_환율.xlsx'))
        fill(wb['환율'], [('USD', kno[y], usd[y][0], usd[y][1], None) for y in years])
        wb.save(pth('05_환율.xlsx'))
    if years[0] == 1:
        wb = openpyxl.load_workbook(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
        fill(wb['개시자본'], [(1, d, v) for d, v in spec['open_eq']] + [(1, '비지배지분', 0)])
        wb.save(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
    elif spec.get('carry'):
        import shutil
        shutil.copy(spec['carry'], os.path.join(folder, '04_전기연결', os.path.basename(spec['carry'])))
    return folder


def run(td, name, spec):
    inp = os.path.join(td, name, 'in')
    build(inp, spec)
    return run_engine(inp, os.path.join(td, name, 'w')) + (os.path.join(td, name, 'w'),)


def pl(P, disc):
    return sum(x['inc'] for x in P['fs']['pl'] if x['disc'] == disc)


def cf_line(P, item):
    return sum(ln['cons'] for ln in P['cf']['lines'] if ln['item'] == item)


def rows_of(rows, code, result=None):
    return [r for r in rows if r['code'] == code and (result is None or r['result'] == result)]


def ok_all(rows, code):
    rs = rows_of(rows, code)
    return bool(rs) and all(r['result'] == 'PASS' for r in rs)


# ------------------------------------------------------------------ 자료
def spec_a(**kw):
    """A: K-IFRS 관계기업(원가 장부) 단계취득 2024-07-01."""
    sp = dict(acq=D(2024, 7, 1), cost=180 * M,
              step=step_row(D(2024, 7, 1), 0.2, 130 * M, '관계기업', 80 * M, re_open=10 * M, pl_cur=6 * M, div_cur=2 * M,
                            oci_acct=EQOCI, oci_open=4 * M, oci_cur=1 * M),
              p_re={1: 100 * M, 2: 152 * M},
              p_rows={INV: ('자산', INV, {1: 180 * M, 2: 180 * M}),
                      '매출': ('수익', '매출액', {1: 150 * M, 2: 140 * M}), '매출원가': ('비용', '매출원가', {1: 100 * M, 2: 100 * M}),
                      '배당금수익': ('수익', '기타수익', {1: 2 * M})},
              p_cf={1: [('영업', '당기순이익', '당기순이익', 52 * M, '당기순이익', ''),
                        ('투자', '투자', '종속기업투자의 취득', -130 * M, '종속취득대가', 'S')],
                    2: [('영업', '당기순이익', '당기순이익', 40 * M, '당기순이익', '')]},
              open_eq=[('자본금', 600 * M), ('이익잉여금', 110 * M), (EQOCI, 4 * M)])
    sp.update(kw)
    return sp


def spec_b(remeasured=True):
    """B: 일반기업회계기준, 지배기업 개별 지분법 장부. 연결상 장부금액(취득일 직전) = 50 + 10 + 6 - 2 = 64, 공정가치 80."""
    cost = 210 * M if remeasured else 194 * M
    gain = 16 * M if remeasured else 0
    inv1, inv2 = cost + 27 * M, cost + 45 * M            # 취득 후 지분법이익 2024 = 30 - 영업권 상각 3, 2025 = 24 - 6
    ni1 = 50 * M + 33 * M + gain
    return dict(std=G_STD, acq=D(2024, 7, 1), cost=cost, gw_life=5,
                step=step_row(D(2024, 7, 1), 0.2, 130 * M, '관계기업', 80 * M),
                eqm=[('S', 1, inv1, cost, None, 27 * M, 0, 0, 0, 0, '지분법이익', None, None, ''),
                     ('S', 2, inv2, cost, None, 18 * M, 0, 0, 0, 0, '지분법이익', None, None, '')],
                p_re={1: 110 * M, 2: 110 * M + ni1},
                p_rows={INV: ('자산', INV, {1: inv1, 2: inv2}),
                        '매출': ('수익', '매출액', {1: 150 * M, 2: 140 * M}), '매출원가': ('비용', '매출원가', {1: 100 * M, 2: 100 * M}),
                        '지분법이익': ('수익', '지분법손익', {1: 33 * M, 2: 18 * M}), '단계취득이익': ('수익', '기타수익', {1: gain})},
                p_cf={1: [('영업', '당기순이익', '당기순이익', ni1, '당기순이익', ''), ('영업', '조정', '지분법이익', -33 * M, '', ''),
                          ('영업', '조정', '단계취득이익', -gain, '', ''), ('투자', '투자', '배당금의 수취', 2 * M, '', ''),
                          ('투자', '투자', '종속기업투자의 취득', -130 * M, '종속취득대가', 'S')],
                      2: [('영업', '당기순이익', '당기순이익', 58 * M, '당기순이익', ''), ('영업', '조정', '지분법이익', -18 * M, '', '')]},
                open_eq=[('자본금', 600 * M), ('이익잉여금', 110 * M)])


def spec_c(std=None, treat='이익잉여금대체'):
    """C: FVOCI 15% (지배기업 장부 45, 기타포괄손익 15) 에서 60%, 2024-01-01, 추가 대가 140."""
    return dict(std=std, acq=D(2024, 1, 1), cost=185 * M, years=(1,),
                step=step_row(D(2024, 1, 1), 0.15, 140 * M, 'FVOCI', 48 * M, oci_acct=FVOCI, oci_open=15 * M, treat=treat),
                p_re={1: 100 * M},
                p_rows={INV: ('자산', INV, {1: 185 * M}), FVOCI: ('자본-OCI누계', FVOCI, {1: 15 * M}),
                        '매출': ('수익', '매출액', {1: 150 * M}), '매출원가': ('비용', '매출원가', {1: 100 * M})},
                p_cf={1: [('영업', '당기순이익', '당기순이익', 50 * M, '당기순이익', ''),
                          ('투자', '투자', '종속기업투자의 취득', -140 * M, '종속취득대가', 'S')]},
                open_eq=[('자본금', 600 * M), ('이익잉여금', 100 * M), (FVOCI, 15 * M)])


def spec_d():
    return dict(acq=D(2024, 1, 1), cost=188 * M, years=(1,),
                step=step_row(D(2024, 1, 1), 0.1, 160 * M, 'FVPL', 33 * M),
                p_re={1: 100 * M},
                p_rows={INV: ('자산', INV, {1: 188 * M}),
                        '매출': ('수익', '매출액', {1: 150 * M}), '매출원가': ('비용', '매출원가', {1: 100 * M})},
                p_cf={1: [('영업', '당기순이익', '당기순이익', 50 * M, '당기순이익', ''),
                          ('투자', '투자', '종속기업투자의 취득', -160 * M, '종속취득대가', 'S')]},
                open_eq=[('자본금', 600 * M), ('이익잉여금', 100 * M)])


def main():
    ck = Check('단계취득(관계기업·FVOCI·FVPL, 일반기준, 해외, 이월, 지분변동 결합)')
    with tmpdir() as td:
        # ---------------------------------------------------------------- A K-IFRS 관계기업
        R, rows, code, wdir = run(td, 'A', spec_a())
        P1, P2 = R['periods']
        ck.true('A verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('A 영업권 = 80 + 130 + 0.4 x 300 - 300', P1['cons'].get('영업권'), 30 * M)
        ck.eq('A 투자주식 상계 후 0', P1['cons'].get(INV, 0), 0)
        ck.eq('A 단계취득 손익 = 재측정 11 + OCI 재분류 5', pl(P1, GAIN), 16 * M)
        ck.eq('A 취득일 전 지분법손익 6', pl(P1, '지분법손익'), 6 * M)
        ck.eq('A 배당금수익 취소(지배기업 장부 2)', pl(P1, '기타수익'), 0)
        ck.eq('A 2024 연결 순이익 = 52 + 50 + 6 - 2 + 16', P1['fs']['ni'], 122 * M)
        ck.eq('A 비지배 순이익 0.4 x 50', P1['fs']['nci_ni'], 20 * M)
        ck.eq('A 비지배지분 0.4 x 350', P1['fs']['nci']['close'], 140 * M)
        ck.eq('A 지분법자본변동 기말 0(재분류)', P1['cons'].get(EQOCI, 0), 0)
        oci = P1['fs']['ci']['oci'].get(EQOCI, {})
        ck.eq('A 기타포괄손익 발생 1', oci.get('gen'), 1 * M)
        ck.eq('A 기타포괄손익 재분류조정 -5', oci.get('recycle'), -5 * M)
        re1 = next(x['amt'] for x in P1['fs']['bs'] if x['disc'] == '이익잉여금')
        ck.eq('A 이익잉여금 = 110 + 지배 순이익 102', re1, 212 * M)
        ck.eq('A 취득 순현금 = -130 + 취득 현금 150', cf_line(P1, '종속기업 취득으로 인한 순현금흐름'), 20 * M)
        ck.eq('A 현금흐름 단계취득 손익 조정 -16', cf_line(P1, GAIN), -16 * M)
        ck.true('A V05 단계취득 행 PASS', len(rows_of(rows, 'V05', 'PASS')) >= 4 and not rows_of(rows, 'V05', 'FAIL'))
        ck.true('A V19 PASS', ok_all(rows, 'V19'))
        ck.true('A V12 자본변동표 PASS', ok_all(rows, 'V12'))
        ck.eq('A 2025 연결 순이익 40 + 40', P2['fs']['ni'], 80 * M)
        ck.eq('A 2025 이익잉여금 212 + 64', next(x['amt'] for x in P2['fs']['bs'] if x['disc'] == '이익잉여금'), 276 * M)
        ck.eq('A 2025 영업권 30', P2['cons'].get('영업권'), 30 * M)
        ck.eq('A 2025 투자주식 0', P2['cons'].get(INV, 0), 0)
        ck.true('A 렌더 게이트', _render_ok(wdir, os.path.join(td, 'A.xlsx')))
        # A2 이월 단독
        carry = sorted(glob.glob(os.path.join(wdir, '연결이월_2024-12-31.json')))
        ck.true('A2 이월 JSON', bool(carry))
        if carry:
            Rs, rows_s, code_s, _ = run(td, 'A2', spec_a(years=(2,), carry=carry[0]))
            Q = Rs['periods'][-1]
            ck.true('A2 단독 verify exit 0', code_s == 0, str(fails(rows_s)[:3]))
            dif = [a for a in set(P2['cons']) | set(Q['cons']) if round(P2['cons'].get(a, 0) - Q['cons'].get(a, 0))]
            ck.true('A2 단독 시산 = 2개년', not dif, str(dif[:5]))
            ck.eq('A2 단독 순이익', Q['fs']['ni'], P2['fs']['ni'])
            ck.eq('A2 단독 비지배지분', Q['fs']['nci']['close'], P2['fs']['nci']['close'])
            ck.eq('A2 단독 현금 기말', Q['cf']['closing'], P2['cf']['closing'])

        # ---------------------------------------------------------------- B 일반기업회계기준 지분법 장부
        R, rows, code, _ = run(td, 'B', spec_b(True))
        P1, P2 = R['periods']
        ck.true('B verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('B 영업권 30 - 상각 3(6개월)', P1['cons'].get('영업권'), 27 * M)
        ck.eq('B 연결 재측정 손익 0(지배기업 장부 반영)', pl(P1, GAIN), 0)
        ck.eq('B 지배기업 장부 단계취득이익 16 유지', pl(P1, '기타수익'), 16 * M)
        ck.eq('B 지분법손익 = 취득일 전 6', pl(P1, '지분법손익'), 6 * M)
        ck.eq('B 2024 연결 순이익 = 99 - 27 + 50 - 3', P1['fs']['ni'], 119 * M)
        ck.true('B V15 PASS(지배기업 개별 = 연결 지배지분)', ok_all(rows, 'V15'))
        ck.true('B V19 PASS', ok_all(rows, 'V19'))
        ck.eq('B 2025 영업권 30 - 9', P2['cons'].get('영업권'), 21 * M)
        ck.eq('B 2025 연결 순이익 58 - 18 + 40 - 6', P2['fs']['ni'], 74 * M)
        R2, rows2, code2, _ = run(td, 'B2', spec_b(False))
        Q1 = R2['periods'][0]
        ck.true('B2 verify exit 0', code2 == 0, str(fails(rows2)[:3]))
        ck.eq('B2 연결 재측정 손익 80 - 64', pl(Q1, GAIN), 16 * M)
        ck.eq('B2 연결 순이익 = B', Q1['fs']['ni'], P1['fs']['ni'])
        ck.eq('B2 영업권 = B', Q1['cons'].get('영업권'), P1['cons'].get('영업권'))
        ck.true('B2 V15 REVIEW(지배기업 장부 재측정 미반영 16)', any(r['result'] == 'REVIEW' and abs(r['value'] + 16 * M) < 1
                                                              for r in rows_of(rows2, 'V15')))

        # ---------------------------------------------------------------- C FVOCI
        R, rows, code, _ = run(td, 'C', spec_c())
        P1 = R['periods'][0]
        ck.true('C verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('C 영업권 = 48 + 140 + 120 - 300', P1['cons'].get('영업권'), 8 * M)
        ck.eq('C 재측정 손익 당기손익 0', pl(P1, GAIN), 0)
        ck.eq('C FVOCI 기말 0(15 + 3 - 18 대체)', P1['cons'].get(FVOCI, 0), 0)
        ck.eq('C 기타포괄손익 발생 3', P1['fs']['ci']['oci'].get(FVOCI, {}).get('gen'), 3 * M)
        ck.eq('C 자본변동표 대체 이익잉여금 +18', P1['fs']['ce']['mv']['transfer'].get('이익잉여금'), 18 * M)
        ck.eq('C 연결 순이익 100', P1['fs']['ni'], 100 * M)
        ck.eq('C 이익잉여금 100 + 18 + 80', next(x['amt'] for x in P1['fs']['bs'] if x['disc'] == '이익잉여금'), 198 * M)
        ck.true('C V12 PASS', ok_all(rows, 'V12'))
        ck.true('C V19 PASS(기타포괄손익 재측정, 대체)', len(rows_of(rows, 'V19', 'PASS')) == 3)
        R, rows, code, _ = run(td, 'C2', spec_c(std=G_STD, treat=None))
        P1 = R['periods'][0]
        ck.true('C2 일반기준 verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('C2 단계취득 손익 = 3 + 15 재분류', pl(P1, GAIN), 18 * M)
        ck.eq('C2 매도가능 평가손익 0', P1['cons'].get(FVOCI, 0), 0)
        ck.eq('C2 연결 순이익 118', P1['fs']['ni'], 118 * M)
        R, rows, code, _ = run(td, 'C3', spec_c(treat=None))
        P1 = R['periods'][0]
        ck.true('C3 기본(유지) verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('C3 FVOCI 기말 18 유지', P1['cons'].get(FVOCI, 0), -18 * M)

        # ---------------------------------------------------------------- D FVPL
        R, rows, code, _ = run(td, 'D', spec_d())
        P1 = R['periods'][0]
        ck.true('D verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('D 재측정이익 33 - 28', pl(P1, GAIN), 5 * M)
        ck.eq('D 영업권 33 + 160 + 120 - 300', P1['cons'].get('영업권'), 13 * M)
        ck.eq('D 연결 순이익 105', P1['fs']['ni'], 105 * M)
        ck.eq('D 취득 순현금 -160 + 150', cf_line(P1, '종속기업 취득으로 인한 순현금흐름'), -10 * M)

        # ---------------------------------------------------------------- E 해외종속
        usd = {'acq': 1000, 1: (1100, 1050), 2: (1200, 1150)}
        sp = spec_a(acq=D(2024, 1, 1), years=(1,), usd=usd,
                    step=step_row(D(2024, 1, 1), 0.2, 130 * M, '관계기업', 80 * M, re_open=10 * M, oci_acct=EQOCI, oci_open=4 * M),
                    p_rows={INV: ('자산', INV, {1: 180 * M}), '매출': ('수익', '매출액', {1: 150 * M}),
                            '매출원가': ('비용', '매출원가', {1: 100 * M})},
                    p_cf={1: [('영업', '당기순이익', '당기순이익', 50 * M, '당기순이익', ''),
                              ('투자', '투자', '종속기업투자의 취득', -130 * M, '종속취득대가', 'S')]})
        R, rows, code, _ = run(td, 'E', sp)
        P1 = R['periods'][0]
        s_cta = 350 * 1.1 - (300 + 50 * 1.05)            # 32.5
        ck.true('E verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('E 영업권 3만 USD x 1,100', P1['cons'].get('영업권'), 33 * M)
        ck.eq('E 단계취득 손익 = 80 - 64 + 4', pl(P1, GAIN), 20 * M)
        ck.eq('E 해외사업환산손익 = 0.6 x 32.5 + 영업권 3', P1['cons'].get('해외사업환산손익'), -(0.6 * s_cta + 3) * M, tol=2)
        ck.eq('E 비지배지분 0.4 x 385', P1['fs']['nci']['close'], 0.4 * 385 * M, tol=1)
        ck.eq('E 연결 순이익 50 + 52.5 + 20', P1['fs']['ni'], 122.5 * M, tol=1)
        ck.true('E V09 PASS', ok_all(rows, 'V09'))

        # ---------------------------------------------------------------- G 단계취득 다음 연도 추가취득
        sp = spec_a(events=[('S', D(2025, 1, 1), '추가취득', 0.6, 0.8, 90 * M, 'Y')])
        sp['p_rows'][INV] = ('자산', INV, {1: 180 * M, 2: 270 * M})
        sp['p_cf'][2] = sp['p_cf'][2] + [('투자', '투자', '종속기업투자 지분 거래', -90 * M, '지분거래', 'S')]
        R, rows, code, _ = run(td, 'G', sp)
        P2 = R['periods'][1]
        ck.true('G verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('G 자본거래 차액 90 - 0.2 x 350', P2['cons'].get(ACC_I), 20 * M)
        ck.eq('G 비지배지분 0.2 x 390', P2['fs']['nci']['close'], 78 * M)
        ck.eq('G 영업권 30 불변', P2['cons'].get('영업권'), 30 * M)
        ck.eq('G 투자주식 0', P2['cons'].get(INV, 0), 0)
        ck.true('G V26 PASS(단계취득 행은 지분율 사슬 밖)', ok_all(rows, 'V26'))

        # ---------------------------------------------------------------- H 입력 결함과 범위 밖
        for nm, row, why in (
                ('H1', step_row(D(2024, 7, 1), 0.2, 130 * M, '관계기업', 80 * M, p1=0.7), '지분율(후)'),
                ('H2', step_row(D(2024, 7, 1), 0.2, 130 * M, '관계기업', None), '공정가치'),
                ('H3', step_row(D(2024, 7, 1), 0.2, 130 * M, 'FVPL', 80 * M, oci_acct=EQOCI, oci_open=4 * M), 'FVPL')):
            R, rows, code, _ = run(td, nm, spec_a(step=row))
            ck.true(f'{nm} V01 FAIL({why})', code == 1 and any(r['code'] == 'V01' and r['result'] == 'FAIL' and why in r['note'] for r in rows))
        R, rows, code, _ = run(td, 'H4', spec_a(step=step_row(D(2024, 8, 1), 0.2, 130 * M, '관계기업', 80 * M)))
        ck.true('H4 이벤트일 불일치 REVIEW(계산 안 함)', any(r['result'] == 'REVIEW' and '단계취득' in r['name'] and '범위 밖' in r['name']
                                                       for r in rows) and not R['periods'][0]['info']['S'].get('step'))
    return ck.done()


def _render_ok(wdir, out):
    res, _ = render_gate(wdir, out)
    if res is None:
        return True
    rc, txt = res
    if rc != 0:
        print(txt[-600:])
    return rc == 0


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
