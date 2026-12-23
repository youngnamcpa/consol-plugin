# -*- coding: utf-8 -*-
"""비상각 PPA 항목 실현(U10): 03_PPA PPA실현 시트(토지 외부 처분 비율, 취득 재고 판매 비율), V21 항목별 롤포워드.

자료(K-IFRS, 국내, 마감전, 연결조정 세율 20%). P 가 2024-01-01 S1 60% 를 200 에 취득. S1 취득일 자본금 100.
  PPA: 토지 공정가치 차액 100(비상각), 재고 차액 50(비상각, 판매 비율로 실현). 이연법인세부채 (100 + 50) x 20% = 30.
  취득: 순자산 공정가치 = 100 + 150 - 30 = 220, 비지배 40% = 88, 영업권 = 200 - 60% x 220 = 68.
  2024 S1 순이익 44(매출 144 - 매출원가 100). 취득 재고 60% 판매: 매출원가 +30, 이연법인세부채 -6.
       연결순이익 = 44 - 30 + 6 = 20, 비지배 = 40% x (44 - 24) = 8, 지배 12.
       기말 차액 토지 100, 재고 20, 이연법인세부채 24. 비지배지분 = 88 + 8 = 96 (= 40% x (144 + 120 - 24)).
  2025 S1 순이익 96(매출 216 - 매출원가 150 + 처분이익 30). 남은 재고 40% 판매(매출원가 +20, 세 -4),
       2025-06-30 토지 50% 외부 처분(처분이익 -50, 세 -10).
       연결순이익 = 96 - 70 + 14 = 40, 비지배 16, 지배 24. 차액 토지 50, 재고 0, 이연법인세부채 10.
       비지배지분 = 96 + 16 = 112 (= 40% x (240 + 50 - 10)). 연결 이익잉여금 = 12 + 24 = 36. 처분이익 = 30 - 50 = -20.
  A 2개년. B 2025 단독(이월 없음, 2024 실현을 개시로 재구성): 2025 값 A 와 같음.
  C 실현 시트 없음: 종전처럼 차액 영구 이월(토지 100, 재고 50).
  D 입력 결함 V01: 상각 항목 실현, 비율 누계 1 초과, 손익 계정 아님.
  E 해외(USD, 환율 고정 1,000, 2025 마감 1,200 평균 1,100): 2025 토지 처분 실현 50 x 1,100 = 55,000, 기말 토지 차액 50 x 1,200 = 60,000.
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key  # noqa: E402

GAIN = '유형자산처분이익'


def spec(years=(1, 2), real=True, bad=None, ccy='KRW'):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    dates = {1: '2024-12-31', 2: '2025-12-31'}
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = dates[y]
    P = {1: dict(현금=300, 투자=200, 자본금=500, 이익잉여금=0), 2: dict(현금=300, 투자=200, 자본금=500, 이익잉여금=0)}
    S = {1: dict(현금=144, 자본금=100, 이익잉여금=0, 매출=144, 매출원가=100, 처분이익=0),
         2: dict(현금=240, 자본금=100, 이익잉여금=44, 매출=216, 매출원가=150, 처분이익=30)}
    col = lambda d, a: [d[y][a] for y in years]   # noqa: E731
    bal = [['P', '현금', '현금및현금성자산', '자산'] + col(P, '현금'), ['P', '종속기업투자', '종속기업투자', '자산'] + col(P, '투자'),
           ['P', '자본금', '자본금', '자본-기타'] + col(P, '자본금'), ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(P, '이익잉여금'),
           ['S1', '현금', '현금및현금성자산', '자산'] + col(S, '현금'), ['S1', '재고자산', '재고자산', '자산'] + [0] * len(years),
           ['S1', '토지', '유형자산', '자산'] + [0] * len(years),
           ['S1', '자본금', '자본금', '자본-기타'] + col(S, '자본금'), ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + col(S, '이익잉여금'),
           ['S1', '매출', '매출액', '수익'] + col(S, '매출'), ['S1', '매출원가', '매출원가', '비용'] + col(S, '매출원가'),
           ['S1', GAIN, '기타수익', '수익'] + col(S, '처분이익')]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['재고자산', '유동자산', 2, ''], ['유형자산', '비유동자산', 3, ''],
            ['종속기업투자', '비유동자산', 4, ''], ['영업권', '비유동자산', 5, ''], ['이연법인세부채', '비유동부채', 6, ''],
            ['자본금', '자본금', 7, ''], ['이익잉여금', '이익잉여금', 8, ''], ['매출액', '매출액', 9, ''], ['매출원가', '매출원가', 10, ''],
            ['기타수익', '기타수익', 11, ''], ['법인세비용', '법인세비용', 12, '']]
    c1 = co('S1', '종속', share=0.6, inv='종속기업투자', acq='2024-01-01', cost=200)
    rates = []
    if ccy != 'KRW':
        c1[3] = ccy
        c1[9] = 1000
        c1[8] = 200000
        rates = [[ccy, 1, 1000, 1000, None], [ccy, 2, 1200, 1100, None]][:len(years)] if years == (1, 2) else [[ccy, 1, 1200, 1100, None]]
        bal[1][4:] = [200000] * len(years)
        bal[0][4:] = [300] * len(years)
        bal[2][4:] = [200300] * len(years)
    ppa = [['S1', '토지', '토지', 100, '비상각', None, None, None, 0.2], ['S1', '재고', '재고자산', 50, '비상각', None, None, None, 0.2]]
    rl = [['S1', '재고', '2024-12-31', 0.6, '매출원가', ''], ['S1', '재고', '2025-03-31', 0.4, '매출원가', ''],
          ['S1', '토지', '2025-06-30', 0.5, GAIN, '']] if real else []
    if bad == 'amort':
        ppa.append(['S1', '설비', '토지', 10, '상각', 60, '토지', '매출원가', 0.2])
        rl.append(['S1', '설비', '2025-01-31', 0.5, GAIN, ''])
    elif bad == 'over':
        rl.append(['S1', '토지', '2025-09-30', 0.6, GAIN, ''])
    elif bad == 'acct':
        rl[-1][4] = '토지'
    return {'설정': st, '회사': [co('P', '지배'), c1], '취득시 자본': [['S1', '자본금', 100, '']], '공시계정': disc, '잔액': bal,
            'PPA': ppa, 'PPA실현': rl, '환율': rates}


def main():
    ck = Check('비상각 PPA 항목 실현(U10)')
    with tmpdir() as td:
        R, rows, code = run_spec(spec(), os.path.join(td, 'A'))
        ck.true('A verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('A 2024 영업권 68', key(R, 'BS.영업권@1'), 68)
        ck.eq('A 2024 연결순이익 20', key(R, 'PL.연결순이익@1'), 20)
        ck.eq('A 2024 비지배 귀속 8', key(R, 'PL.비지배귀속@1'), 8)
        ck.eq('A 2024 연결 매출원가 130', key(R, 'PL.매출원가@1'), 130)
        ck.eq('A 2024 재고자산 20', key(R, 'BS.재고자산@1'), 20)
        ck.eq('A 2024 유형자산 100', key(R, 'BS.유형자산@1'), 100)
        ck.eq('A 2024 이연법인세부채 24', key(R, 'BS.이연법인세부채@1'), 24)
        ck.eq('A 2024 비지배지분 96', key(R, 'BS.비지배지분@1'), 96)
        ck.eq('A 2025 연결순이익 40', key(R, 'PL.연결순이익@2'), 40)
        ck.eq('A 2025 비지배 귀속 16', key(R, 'PL.비지배귀속@2'), 16)
        ck.eq('A 2025 매출원가 170', key(R, 'PL.매출원가@2'), 170)
        ck.eq('A 2025 기타수익(처분이익) -20', key(R, 'PL.기타수익@2'), -20)
        ck.eq('A 2025 재고자산 0', key(R, 'BS.재고자산@2') or 0, 0)
        ck.eq('A 2025 유형자산 50', key(R, 'BS.유형자산@2'), 50)
        ck.eq('A 2025 이연법인세부채 10', key(R, 'BS.이연법인세부채@2'), 10)
        ck.eq('A 2025 비지배지분 112', key(R, 'BS.비지배지분@2'), 112)
        ck.eq('A 2025 이익잉여금 36', key(R, 'BS.이익잉여금@2'), 36)
        v21 = [r for r in rows if r['code'] == 'V21']
        ck.true('A V21 항목별 롤포워드·독립 재계산 행 있음, 전부 PASS', len(v21) >= 8 and all(r['result'] == 'PASS' for r in v21), str(len(v21)))
        R, rows, code = run_spec(spec(years=(2,)), os.path.join(td, 'B'))
        ck.true('B 2025 단독(재구성) verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('B 연결순이익 40', key(R, 'PL.연결순이익@1'), 40)
        ck.eq('B 유형자산 50', key(R, 'BS.유형자산@1'), 50)
        ck.eq('B 재고자산 0', key(R, 'BS.재고자산@1') or 0, 0)
        ck.eq('B 비지배지분 112', key(R, 'BS.비지배지분@1'), 112)
        ck.eq('B 이연법인세부채 10', key(R, 'BS.이연법인세부채@1'), 10)
        R, rows, code = run_spec(spec(real=False), os.path.join(td, 'C'))
        ck.true('C 실현 시트 없음 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('C 2025 유형자산 100(영구 이월)', key(R, 'BS.유형자산@2'), 100)
        ck.eq('C 2025 재고자산 50', key(R, 'BS.재고자산@2'), 50)
        ck.true('C V21 행 없음', not any(r['code'] == 'V21' for r in rows), '')
        for b in ('amort', 'over', 'acct'):
            R, rows, code = run_spec(spec(bad=b), os.path.join(td, 'D' + b))
            ck.true(f'D {b} V01', code == 1 and rows and any(r['code'] == 'V01' and r['result'] == 'FAIL' and 'PPA실현' in r['note'] for r in rows),
                    str(code))
        R, rows, code = run_spec(spec(ccy='USD'), os.path.join(td, 'E'))
        ck.true('E 해외 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('E 2025 처분이익 조정 = -50 x 1,100', key(R, 'ENTRY.PPA상각.' + GAIN + '@2'), 55000)
        ck.eq('E 2025 유형자산 = 50 x 1,200', key(R, 'BS.유형자산@2'), 60000)
        ck.eq('E 2025 재고자산 0', key(R, 'BS.재고자산@2') or 0, 0)
        ck.eq('E 2025 이연법인세부채 = 10 x 1,200', key(R, 'BS.이연법인세부채@2'), 12000)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
