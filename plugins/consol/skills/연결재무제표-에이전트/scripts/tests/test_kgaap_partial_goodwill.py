# -*- coding: utf-8 -*-
"""일반기업회계기준 지배력 유지 일부처분의 영업권: 기본 정책 nci_transfer(영업권 유지, 처분비율 몫 비지배지분 대체).

근거: 일반기업회계기준 제4장 문단 실4.33(처분 장부금액 = 순자산 x 처분 지분율 + 영업권 잔액 x 처분비율, 차액은 연결자본잉여금)과
제4장 적용사례6(일부 처분 후 연결조정분개에 영업권 전액을 두고 비지배지분에 영업권 x 비지배 영업권 비율을 더하며, 영업권상각비도
그 비율만큼 비지배지분에 귀속). 종전 엔진은 영업권을 처분비율만큼 제거했다(선택값 pro_rata 로 남김).

자료(_case_events): S 취득 2024-01-01 80%, 취득대가 300, 순자산 300 -> 영업권 60, 내용연수 5년(연 12).
S 순이익 2024 50(2024 말 순자산 350), 2025 40(2025 말 390). 금액 단위 M.

  A 2025-01-01 80% 에서 60% 일부처분, 대가 100
    2024 상각 12 -> 이벤트일 영업권 48. 비지배 대체 48 x 0.25 = 12, 비지배 영업권 비율 0.25
    비지배 조정 0.2 x 350 = 70, 연결자본잉여금 = 100 - 70 - 12 = 18
    2025 상각 12(영업권 유지), 그중 비지배 몫 0.25 x 12 = 3. 기말 영업권 36
    비지배 순이익 = 0.4 x 40 - 3 = 13, 비지배지분 기말 = 0.4 x 390 + 0.25 x 36 = 165, 연결순이익 = 40 + 40 - 12 = 68
  B 2024-07-01 일부처분(같은 비율, 대가 100) 2개년과 2025 단독(이월 JSON) 일치
    2024 상각 1~6월 6, 이벤트일 영업권 54, 대체 13.5, 7~12월 상각 6 중 비지배 1.5. 2025 비지배지분 = 0.4 x 390 + 0.25 x 36 = 165
  C B 뒤 2025-01-01 추가취득 60% 에서 80%, 대가 90: 비지배 영업권 0.25 x 48 x (0.2 / 0.4) = 6 을 지배기업으로 환원(비율 0.125), REVIEW
    비지배지분 기말 = 0.2 x 390 + 0.125 x 36 = 82.5
  D 정책 pro_rata 선택은 REVIEW(적용사례와 다름)
"""
import datetime as dt
import glob
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import M, tmpdir, run_engine, fails, Check  # noqa: E402
import _case_events as CE  # noqa: E402

D = dt.date
G = '일반기업회계기준'
SURP = '연결자본잉여금(지분거래)'


def run(td, name, spec):
    inp = os.path.join(td, name, 'in')
    CE.build(inp, spec)
    return run_engine(inp, os.path.join(td, name, 'w')) + (os.path.join(td, name, 'w'),)


def main():
    ck = Check('일반기준 일부처분 영업권 유지·비지배 대체(nci_transfer)')
    with tmpdir() as td:
        sell = ('S', D(2025, 1, 1), '일부처분', 0.8, 0.6, 100 * M, 'Y', None, None, None, None, CE.GAIN)
        R, rows, code, _ = run(td, 'A', dict(std=G, gw_life=5, p=0.8, cost=300 * M, p_inv={2: -75 * M}, p_gain={2: 25 * M}, events=[sell]))
        P = R['periods'][-1]
        ck.true('A verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('A 영업권 기말 36(유지, 상각만)', P['cons'].get('영업권'), 36 * M)
        ck.eq('A 영업권 상각 2025 = 12', (P['info']['S'].get('gw') or {}).get('amort'), 12 * M)
        ck.eq('A 연결자본잉여금 = 100 - 70 - 12', P['cons'].get(SURP), -18 * M)
        ck.eq('A 비지배 지분변동 = 70 + 12', P['fs']['nci'].get('eqtx'), 82 * M)
        ck.eq('A 비지배 순이익 = 0.4 x 40 - 0.25 x 12', P['fs']['nci_ni'], 13 * M)
        ck.eq('A 비지배지분 기말 = 0.4 x 390 + 0.25 x 36', P['fs']['nci']['close'], 165 * M)
        ck.eq('A 연결순이익 = 40 + 40 - 12', P['fs']['ni'], 68 * M)
        ck.eq('A 지배 귀속 = 68 - 13', P['fs']['own_ni'], 55 * M)

        sell_b = ('S', D(2024, 7, 1), '일부처분', 0.8, 0.6, 100 * M, 'Y', None, None, None, None, CE.GAIN)
        spec_b = dict(std=G, gw_life=5, p=0.8, cost=300 * M, p_inv={1: -75 * M}, p_gain={1: 25 * M}, events=[sell_b])
        R, rows, code, wdir = run(td, 'B', spec_b)
        P1, P2 = R['periods']
        ck.true('B verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('B 2024 영업권 48', P1['cons'].get('영업권'), 48 * M)
        ck.eq('B 2025 영업권 36', P2['cons'].get('영업권'), 36 * M)
        ck.eq('B 2025 비지배지분 = 0.4 x 390 + 0.25 x 36', P2['fs']['nci']['close'], 165 * M, tol=1)
        ck.eq('B 2025 비지배 순이익 = 16 - 3', P2['fs']['nci_ni'], 13 * M, tol=1)
        carry = sorted(glob.glob(os.path.join(wdir, '연결이월_2024-12-31.json')))
        ck.true('B 이월 JSON', bool(carry))
        if carry:
            R1, rows1, code1, _ = run(td, 'B1', dict(spec_b, years=(2,), carry=carry[0]))
            Q = R1['periods'][-1]
            ck.true('B 단독 verify exit 0', code1 == 0, str(fails(rows1)[:3]))
            dif = [a for a in set(P2['cons']) | set(Q['cons']) if round(P2['cons'].get(a, 0) - Q['cons'].get(a, 0))]
            ck.true('B 단독 시산 = 2개년', not dif, str(dif[:5]))
            ck.eq('B 단독 비지배 순이익', Q['fs']['nci_ni'], P2['fs']['nci_ni'])

        buy = ('S', D(2025, 1, 1), '추가취득', 0.6, 0.8, 90 * M, 'Y')
        R, rows, code, _ = run(td, 'C', dict(spec_b, p_inv={1: -75 * M, 2: 90 * M}, events=[sell_b, buy]))
        P = R['periods'][-1]
        ck.true('C verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('C 비지배지분 = 0.2 x 390 + 0.125 x 36', P['fs']['nci']['close'], 82.5 * M, tol=1)
        ck.eq('C 영업권 36', P['cons'].get('영업권'), 36 * M)
        ck.true('C 비지배 영업권 환원 REVIEW', any(r['result'] == 'REVIEW' and '비지배 영업권' in r['name'] for r in rows))

        R, rows, code, _ = run(td, 'D', dict(std=G, gw_life=5, p=0.8, cost=300 * M, p_inv={2: -75 * M}, p_gain={2: 25 * M}, events=[sell],
                                            policy={'goodwill_on_partial_disposal': 'pro_rata'}))
        ck.true('D pro_rata verify exit 0', code == 0, str(fails(rows)[:3]))
        ck.eq('D pro_rata 영업권 = 48 x 0.75 - 9', R['periods'][-1]['cons'].get('영업권'), 27 * M)
        rv = R['meta'].get('policy', {}).get('review', [])
        ck.true('D pro_rata 선택 REVIEW', any(x[0] == 'REVIEW' and x[1] == 'goodwill_on_partial_disposal' for x in rv), str(rv)[:200])
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
