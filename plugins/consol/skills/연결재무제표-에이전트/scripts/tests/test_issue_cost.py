# -*- coding: utf-8 -*-
"""지분율이 그대로인 종속기업 유상증자의 신주발행비(KC-NCI-019).

지배기업 납입분 해당 발행비는 연결실체 내부 자금거래 비용이라 연결 당기손익, 비지배 납입분 해당 발행비는 종속기업 자본 차감(순자산).
귀속은 지분율대로. 종전 엔진은 발행비 전액 해당 지배 몫(1.2 + 0.48)을 자본거래 차액(지분거래차액)으로 남겼다.

자료(_case_events, K-IFRS): S 60%, 취득대가 250, 2025-01-01 유상증자 발행 총액 100(지배 60, 외부 40), 발행비 2,
  S 순자산 증가 K = 98(자본금 20, 주식발행초과금 78). 지분율 60% 그대로. 금액 단위 M.
  손계산: 발행비 중 지배 납입분 E = 60 - 0.6 x 98 = 1.2 -> 연결 비용(종속기업 신주발행비, 판매비와관리비)
          비지배 납입분 발행비 0.8 은 자본 차감, 지분율대로 귀속하므로 지배 몫 0.6 x 0.8 = 0.48 만 자본거래 차액(차변)으로 남는다.
          비지배 순이익 = 0.4 x 40 - 0.4 x 1.2 = 15.52, 비지배지분 기말 = 0.4 x (390 + 98) = 195.2
          연결순이익 = 40 + 40 - 1.2 = 78.8
"""
import datetime as dt
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import M, tmpdir, run_engine, fails, Check  # noqa: E402
import _case_events as CE  # noqa: E402

D = dt.date
ACC_I = '지분거래차액'
COST = '종속기업 신주발행비'


def main():
    ck = Check('지분율 불변 증자 신주발행비')
    with tmpdir() as td:
        inp = os.path.join(td, 'E', 'in')
        CE.build(inp, dict(p=0.6, cost=250 * M, p_inv={2: 60 * M}, s_cap={2: {'자본금': 20 * M, '주식발행초과금': 78 * M}},
                           events=[('S', D(2025, 1, 1), '유상증자', 0.6, 0.6, 60 * M, 'Y', 98 * M)]))
        R, rows, code = run_engine(inp, os.path.join(td, 'E', 'w'))
        P = R['periods'][-1]
        ck.true('verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('연결 비용 신주발행비 = 60 - 0.6 x 98', P['cons'].get(COST), 1.2 * M)
        ck.eq('자본거래 차액 = 0.6 x 0.8(비지배 납입분 발행비의 지배 몫)', P['cons'].get(ACC_I, 0), 0.48 * M)
        ck.eq('연결순이익 = 80 - 1.2', P['fs']['ni'], 78.8 * M)
        ck.eq('비지배 순이익 = 16 - 0.48', P['fs']['nci_ni'], 15.52 * M)
        ck.eq('비지배지분 기말 = 0.4 x 488', P['fs']['nci']['close'], 195.2 * M)
        ck.true('신주발행비 REVIEW', any(r['result'] == 'REVIEW' and '신주발행비' in r['name'] for r in rows))
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
