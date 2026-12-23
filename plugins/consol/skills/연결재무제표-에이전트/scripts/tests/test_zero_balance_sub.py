# -*- coding: utf-8 -*-
"""잔액이 모두 0 인 종속기업(영업권·공정가치 차액만 있는 사례)과 잔액 행이 없는 종속기업.

종전 결함: 잔액 행이 있어도 금액이 모두 0 이면 '회사 잔액이 없음' V01 로 거부했다.
수정: 잔액 행이 있고 금액이 0 이면 정상 입력(INFO 가정 행), 잔액 행 자체가 없으면(시트 누락) 계속 V01.
사례
  국내: P 가 S 를 2024-01-01 에 50 에 100% 취득, S 취득일 자본 0, 잔액은 이익잉여금 0 한 줄. 영업권 50
  해외: S(USD) 취득대가 USD 50 x 취득일 환율 1,000 = 50,000, 기말환율 1,100. 영업권 기말 55,000, 환산차이 5,000
"""
import datetime as dt
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import Check, fails, run_engine, tmpdir  # noqa: E402
from _case_mini import make, net, bs  # noqa: E402

D = dt.date
DISCS = [('종속기업투자', '비유동자산', 1, ''), ('영업권', '비유동자산', 2, ''), ('자본금', '자본금', 3, ''),
         ('기타포괄손익누계액', '기타포괄손익누계액', 4, '재분류'), ('이익잉여금', '이익잉여금', 5, '')]


def build(folder, ccy, cost, rate, sub_rows=True):
    bal = [('P', '종속기업투자', '종속기업투자', '자산', cost), ('P', '자본금', '자본금', '자본-기타', cost)]
    if sub_rows:
        bal.append(('S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0))
    rates = [('USD', 1, 1100, 1100, None)] if ccy == 'USD' else None
    return make(folder, {'기준일1': D(2024, 12, 31)},
                [('P', 'P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
                 ('S', 'S', '종속', ccy, 0, 1, '종속기업투자', D(2024, 1, 1), cost, rate, None, None, None, None, 'N', None, None, '')],
                [('S', '이익잉여금', 0, '')], DISCS, bal, rates=rates)


def main():
    C = Check('잔액 0 종속기업 정상 입력')
    with tmpdir() as T:
        R, rows, code = run_engine(build(os.path.join(T, 'in_krw'), 'KRW', 50, None), os.path.join(T, 'w_krw'))
        C.true('[국내] verify exit 0', code == 0, '; '.join(fails(rows))[:400])
        C.true('[국내] V01 입력 결함 없음', not R['errors'], '; '.join(R['errors'])[:300])
        C.true('[국내] INFO 가정 행', any(a[0] == '잔액' and a[1] == 'S' for a in R['assumptions']))
        C.eq('[국내] 영업권', bs(R, 0, '영업권'), 50)
        C.eq('[국내] 자산총계', R['periods'][0]['fs']['bs_tot']['자산'], 50)
        R, rows, code = run_engine(build(os.path.join(T, 'in_usd'), 'USD', 50000, 1000), os.path.join(T, 'w_usd'))
        C.true('[해외] verify exit 0', code == 0, '; '.join(fails(rows))[:400])
        C.true('[해외] V01 입력 결함 없음', not R['errors'], '; '.join(R['errors'])[:300])
        C.eq('[해외] 영업권 기말', bs(R, 0, '영업권'), 55000)
        C.eq('[해외] 영업권 환산 분개', net(R, 0, '환산', '영업권'), 5000)
        C.eq('[해외] 해외사업환산손익 환산 분개', net(R, 0, '환산', '해외사업환산손익'), -5000)
        C.eq('[해외] 기타포괄손익누계액', bs(R, 0, '기타포괄손익누계액'), 5000)
        # 잔액 행이 없는 종속기업(시트 누락)은 계속 V01
        R, rows, code = run_engine(build(os.path.join(T, 'in_none'), 'KRW', 50, None, sub_rows=False), os.path.join(T, 'w_none'))
        C.true('[행 없음] V01', any('S 잔액 행이 없음' in e for e in R['errors']), '; '.join(R['errors'])[:300])
        C.true('[행 없음] verify FAIL', code != 0)
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
