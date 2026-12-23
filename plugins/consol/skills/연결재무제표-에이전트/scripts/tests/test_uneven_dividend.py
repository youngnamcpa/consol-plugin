# -*- coding: utf-8 -*-
"""불균등배당: 지배기업 수취액이 지분율 x 지급총액과 다를 때(KC-NCI-007).

종전 결함: 비지배주주 수취액 전액을 비지배지분에서 빼고 부의 이전을 자본에 배분하지 않아 V07(지분율 x 순자산)이 FAIL.
사례(단위 M, 국내, 세율 0, 기준일 2024-12-31 하나)
  P 가 S 를 2024-01-01 에 180 에 60% 취득. S 취득일 자본 자본금 100, 이익잉여금 200 (순자산 300, 비지배 120, 영업권 0)
  2024 S 순이익 50, 배당 20 중 P 수취 Dp (불균등 6, 균등 12)
손계산(n = 0.4, D = 20)
  비지배지분 차감 = n x D = 8, 부의 이전 wt = (D - Dp) - n x D = 14 - 8 = 6 (지배 자본 차감)
  비지배지분 기말 = 120 + n x 50 - 8 = 132 = n x 종속 순자산 330
  연결순이익 = P 순이익 Dp + 50 - Dp = 50, 비지배 20, 지배 30
  연결 이익잉여금(마감후) = P 이익잉여금 0 + 지배 순이익 30, 자본거래 계정 -6
  자본: 200 + 30 - 6 + 132 = 356 = 자산 P 현금 26 + S 현금 330 (불균등)
일반기업회계기준은 같은 금액을 연결자본조정(지분거래) 계정으로. 균등배당(Dp = 12)은 자본거래 줄 없음, 비지배 차감 8.
"""
import datetime as dt
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _case_mini import make, net, bs, vfail  # noqa: E402

D = dt.date


def build(folder, dp, std=None):
    st = {'기준일1': D(2024, 12, 31)}
    if std:
        st['적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'] = std
    cash_p = 200 * M - 180 * M + dp
    return make(folder, st,
                [('P', 'P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
                 ('S', 'S', '종속', 'KRW', 0, 0.6, '종속기업투자', D(2024, 1, 1), 180 * M, None, None, None, None, None, 'N', None, None, '')],
                [('S', '자본금', 100 * M, ''), ('S', '이익잉여금', 200 * M, '')],
                [('현금및현금성자산', '유동자산', 1, ''), ('종속기업투자', '비유동자산', 2, ''), ('자본금', '자본금', 3, ''),
                 ('이익잉여금', '이익잉여금', 4, ''), ('매출액', '매출액', 5, ''), ('배당금수익', '금융수익', 6, '')],
                [('P', '현금', '현금및현금성자산', '자산', cash_p), ('P', '종속기업투자', '종속기업투자', '자산', 180 * M),
                 ('P', '자본금', '자본금', '자본-기타', 200 * M), ('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0),
                 ('P', '배당금수익', '배당금수익', '수익', dp),
                 ('S', '현금', '현금및현금성자산', '자산', 330 * M), ('S', '자본금', '자본금', '자본-기타', 100 * M),
                 ('S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 180 * M), ('S', '매출', '매출액', '수익', 50 * M)],
                sheets02={'배당': [(1, 'S', 'P', 20 * M, dp, '배당금수익', '')]})


def case(C, T, tag, dp, std, acct):
    R, rows, code = run_engine(build(os.path.join(T, 'in_' + tag), dp, std), os.path.join(T, 'w_' + tag))
    C.true(f'[{tag}] verify exit 0', code == 0, '; '.join(fails(rows))[:400])
    C.true(f'[{tag}] V07 FAIL 없음', not vfail(rows, 'V07'), '; '.join(vfail(rows, 'V07')))
    f = R['periods'][0]['fs']
    wt = (20 * M - dp) - 0.4 * 20 * M
    C.eq(f'[{tag}] 배당 분개 비지배지분 = n x D', net(R, 0, '배당', '비지배지분'), 8 * M)
    C.eq(f'[{tag}] 배당 분개 자본거래 계정 = 부의 이전', net(R, 0, '배당', acct) if acct else 0, wt)
    C.eq(f'[{tag}] 배당 분개 배당금수익 제거', net(R, 0, '배당', '배당금수익'), dp)
    C.eq(f'[{tag}] 비지배지분 기말 = n x 순자산', f['nci']['close'], 132 * M)
    C.eq(f'[{tag}] 비지배지분 배당', f['nci']['div'], -8 * M)
    C.eq(f'[{tag}] 연결순이익', f['ni'], 50 * M)
    C.eq(f'[{tag}] 비지배 순이익', f['nci_ni'], 20 * M)
    C.eq(f'[{tag}] 연결 이익잉여금', bs(R, 0, '이익잉여금'), 30 * M)
    C.eq(f'[{tag}] 자산총계', f['bs_tot']['자산'], 200 * M - 180 * M + dp + 330 * M)
    if acct:
        disc = R['meta']['acc'].get(acct, {}).get('disc', acct)
        C.eq(f'[{tag}] 재무상태표 자본거래 계정', bs(R, 0, disc), -wt)
        C.eq(f'[{tag}] 자본변동표 배당 줄 자본거래 계정', f['ce']['mv']['div_nci'].get(disc), -wt)
        C.eq(f'[{tag}] 자본변동표 그 밖 줄 0', f['ce']['mv']['other'].get(disc), 0)
        C.true(f'[{tag}] 불균등배당 REVIEW', any(r['result'] == 'REVIEW' and '불균등배당' in r['name'] for r in rows))
    else:
        C.true(f'[{tag}] 자본거래 줄 없음', not [e for e in R['periods'][0]['entries'] if e.get('eqtx') == 'DIV'])
    C.eq(f'[{tag}] 자본변동표 비지배 배당', f['ce']['mv']['div_nci']['NCI'], -8 * M)
    C.true(f'[{tag}] V12 FAIL 없음', not vfail(rows, 'V12'), '; '.join(vfail(rows, 'V12')))


def main():
    C = Check('불균등배당 비지배 배분과 부의 이전')
    with tmpdir() as T:
        case(C, T, '불균등 K-IFRS', 6 * M, None, '지분거래차액')
        case(C, T, '불균등 일반기준', 6 * M, '일반기업회계기준', '연결자본조정(지분거래)')
        case(C, T, '균등', 12 * M, None, None)
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
