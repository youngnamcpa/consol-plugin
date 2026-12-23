# -*- coding: utf-8 -*-
"""관계기업 영향력 유지 지분율 변동(U20 확장): 불균등 유상증자·유상감자 희석, 추가취득 트랜치 투자차액. V22.

정답은 이 파일의 손계산(엔진 계산 함수 import 없음). 국내, 세율 0, 마감전, 지분변동 행 이벤트일까지 손익 비율(w) 입력.
A K-IFRS 희석(유상증자 불참): P 30% 원가 300,000, A 취득일 순자산 1,000,000(투자차액 0).
    2024 A 순이익 100,000, 기타포괄이익(재분류 대상) 20,000. 2024-12-31 A 유상증자 880,000(P 불참), 지분율 30% 에서 20%, w = 1.
    처분 직전 투자주식 = 300,000 + 30,000 + 6,000 = 336,000
    변동 후 = 336,000 x 20/30 + 0.2 x 880,000 = 224,000 + 176,000 = 400,000(= 0.2 x 2,000,000)
    재분류 = 6,000 x 10/30 = 2,000, 간주 처분이익 = 400,000 - 336,000 + 2,000 = 66,000, 남는 지분법 기타포괄 4,000
    2025 A 순이익 50,000: 지분법손익 10,000, 투자주식 410,000
B 일반기업회계기준 유상증자 지분율 증가(투자차액 내용연수 5년): P 30% 원가 300,000, A 순자산 1,000,000.
    2024-06-30 유상증자 1,000,000 중 P 600,000 납입, 30% 에서 40%, w = 0(2024 순이익 0).
    추가 투자차액 = 600,000 - (0.4 x 2,000,000 - 0.3 x 1,000,000) = 100,000. 2024 상각 6개월 10,000, 투자주식 890,000
    2025 A 순이익 100,000: 지분 40,000, 상각 20,000(누계 18개월 30,000), 지분법손익 20,000, 투자주식 910,000
C 일반기업회계기준 유상감자: P 30% 원가 300,000, A 순자산 1,000,000. 2024-12-31 감자 600,000 중 P 240,000 수령, 30% 에서 20%.
    변동 후 = 300,000 x 20/30 - 0.2 x 600,000 = 80,000, 처분이익 = 80,000 - 300,000 + 240,000 = 20,000
    P 장부 투자주식 60,000(300,000 - 수령 240,000) 이라 연결조정 +20,000 이 처분이익
D K-IFRS 추가취득: P 20% 원가 200,000, A 순자산 1,000,000. 2024-12-31 10% 추가 취득.
    D1 대가 80,000: 투자차액 = 80,000 - 0.1 x 1,000,000 = -20,000, 염가매수차익 20,000, 투자주식 300,000
    D2 대가 130,000: 추가 투자차액 30,000, 투자주식 330,000. 2025 A 순이익 100,000: 지분법손익 30,000, 투자주식 360,000
E 입력 결함 V01: 추가취득인데 지분율 감소, 유상증자 순자산 변동액 공란
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import run_spec, key, GAAP_KEY  # noqa: E402

GAAP = '일반기업회계기준'
INV = '관계기업투자'
GAIN = '관계기업투자처분손익'
DISC = [['현금및현금성자산', '유동자산', 1, ''], [INV, '비유동자산', 2, ''], ['자본금', '자본금', 3, ''], ['이익잉여금', '이익잉여금', 4, ''],
        [GAIN, '기타수익', 5, ''], ['지분법손익', '지분법손익', 6, '']]


def co(code, kind, share=1.0, inv=None, acq=None, cost=None, life=None):
    return [code, code, kind, 'KRW', 0, share, inv, acq, cost, None, None, None, None, None, 'N', None, None, '', None, life, None]


def info(k, na, ni, R=None):
    return ['A', k, na, ni, R, None, None, None, None, '', None, None, None, None, None, None, None, None, None, None, None, '']


def ev(date, typ, p0, p1, C, dna, w, gain=GAIN):
    return ['A', date, typ, p0, p1, C, 'Y', dna, None, w, None, gain, '']


def spec(share, cost, book, cash, infos, events, gaap=None, life=None, years=2):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '기준일2': '2025-12-31',
          '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    if years == 1:
        del st['기준일2']
    if gaap:
        st[GAAP_KEY] = gaap
    cap = book + cash
    bal = [['P', INV, INV, '자산'] + [book] * years, ['P', '현금', '현금및현금성자산', '자산'] + [cash] * years,
           ['P', '자본금', '자본금', '자본-기타'] + [cap] * years, ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + [0] * years]
    return {'설정': st, '회사': [co('P', '지배'), co('A', '관계기업', share, INV, '2024-01-01', cost, life=life)],
            '취득시 자본': [['A', '자본금', 1000000, '']], '공시계정': DISC, '잔액': bal, '관계기업': infos[:years], '지분변동': events,
            '개시자본': [[1, '자본금', cap], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}


def v22_ok(rows):
    v = [r for r in rows or [] if r['code'] == 'V22']
    return bool(v) and not any(r['result'] == 'FAIL' for r in v), [r['name'][:60] for r in v if r['result'] == 'FAIL']


def main():
    C = Check('관계기업 영향력 유지 지분율 변동(U20 확장)')
    with tmpdir() as T:
        w = lambda n: os.path.join(T, n)  # noqa: E731
        # A K-IFRS 희석
        sA = spec(0.3, 300000, 300000, 0, [info(1, 2000000, 100000, R=20000), info(2, 2050000, 50000, R=20000)],
                  [ev('2024-12-31', '유상증자', 0.3, 0.2, 0, 880000, 1)])
        R, rows, code = run_spec(sA, w('A'))
        C.true('A verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('A 2024 투자주식 400,000', key(R, 'BS.관계기업투자@1'), 400000)
        C.eq('A 2024 지분법손익 30,000', key(R, 'PL.지분법손익@1'), 30000)
        C.eq('A 2024 간주 처분이익 66,000', key(R, f'PL.{GAIN}@1'), 66000)
        C.eq('A 2025 지분법손익 10,000', key(R, 'PL.지분법손익@2'), 10000)
        C.eq('A 2025 투자주식 410,000', key(R, 'BS.관계기업투자@2'), 410000)
        ok, bad = v22_ok(rows)
        C.true('A V22 FAIL 없음(희석 독립 재계산 포함)', ok and any('유상증자' in r['name'] for r in rows if r['code'] == 'V22'), str(bad))
        # B 일반기업회계기준 증가, 트랜치 상각
        sB = spec(0.3, 300000, 900000, 0, [info(1, 2000000, 0), info(2, 2100000, 100000)],
                  [ev('2024-06-30', '유상증자', 0.3, 0.4, 600000, 1000000, 0)], gaap=GAAP, life=5)
        R, rows, code = run_spec(sB, w('B'))
        C.true('B verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('B 2024 지분법손익 -10,000(추가 투자차액 6개월 상각)', key(R, 'PL.지분법손익@1'), -10000)
        C.eq('B 2024 투자주식 890,000', key(R, 'BS.관계기업투자@1'), 890000)
        C.eq('B 2025 지분법손익 20,000', key(R, 'PL.지분법손익@2'), 20000)
        C.eq('B 2025 투자주식 910,000', key(R, 'BS.관계기업투자@2'), 910000)
        C.eq('B 처분손익 없음', key(R, f'PL.{GAIN}@1') or 0, 0)
        ok, bad = v22_ok(rows)
        C.true('B V22 FAIL 없음', ok, str(bad))
        # C 일반기업회계기준 감자
        sC = spec(0.3, 300000, 60000, 240000, [info(1, 400000, 0)], [ev('2024-12-31', '유상감자', 0.3, 0.2, 240000, 600000, 1)],
                  gaap=GAAP, years=1)
        R, rows, code = run_spec(sC, w('C'))
        C.true('C verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('C 투자주식 80,000', key(R, 'BS.관계기업투자@1'), 80000)
        C.eq('C 처분이익 20,000', key(R, f'PL.{GAIN}@1'), 20000)
        # D 추가취득
        sD1 = spec(0.2, 200000, 280000, 0, [info(1, 1000000, 0)], [ev('2024-12-31', '추가취득', 0.2, 0.3, 80000, None, 1)], years=1)
        R, rows, code = run_spec(sD1, w('D1'))
        C.true('D1 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('D1 투자주식 300,000', key(R, 'BS.관계기업투자@1'), 300000)
        C.eq('D1 염가매수차익 20,000', key(R, f'PL.{GAIN}@1'), 20000)
        sD2 = spec(0.2, 200000, 330000, 0, [info(1, 1000000, 0), info(2, 1100000, 100000)],
                   [ev('2024-12-31', '추가취득', 0.2, 0.3, 130000, None, 1)])
        R, rows, code = run_spec(sD2, w('D2'))
        C.true('D2 verify exit 0', code == 0, '; '.join(fails(rows or []))[:300])
        C.eq('D2 2024 투자주식 330,000', key(R, 'BS.관계기업투자@1'), 330000)
        C.eq('D2 2024 처분손익 없음', key(R, f'PL.{GAIN}@1') or 0, 0)
        C.eq('D2 2025 지분법손익 30,000', key(R, 'PL.지분법손익@2'), 30000)
        C.eq('D2 2025 투자주식 360,000', key(R, 'BS.관계기업투자@2'), 360000)
        ok, bad = v22_ok(rows)
        C.true('D2 V22 FAIL 없음', ok, str(bad))
        # E 입력 결함
        sE = spec(0.2, 200000, 280000, 0, [info(1, 1000000, 0)], [ev('2024-12-31', '추가취득', 0.3, 0.2, 80000, None, 1)], years=1)
        R, rows, code = run_spec(sE, w('E1'))
        C.true('E1 추가취득 지분율 감소 V01', code != 0 and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows or []), str(code))
        sE2 = spec(0.3, 300000, 300000, 0, [info(1, 2000000, 0)], [ev('2024-12-31', '유상증자', 0.3, 0.2, 0, None, 1)], years=1)
        R, rows, code = run_spec(sE2, w('E2'))
        C.true('E2 유상증자 순자산 변동액 공란 V01', code != 0 and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows or []), str(code))
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
