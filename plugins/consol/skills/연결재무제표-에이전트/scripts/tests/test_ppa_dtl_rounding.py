# -*- coding: utf-8 -*-
"""PPA 이연법인세 끝전: 국내 종속기업 이연법인세부채 잔액 = 잔여 차액 x 세율을 한 번 반올림, 기간 세효과 = 기초 잔액 - 기말 잔액.

종전 엔진은 기간마다 세효과(상각액 x 세율)를 반올림해 누적해 잔액 x 세율 독립 재계산(V10)과 1원씩 벌어졌다.
자료(K-IFRS, 국내, 마감전). P 가 2024-01-01 S1 100% 를 1,500 에 취득. S1 자본금 1,000.
  PPA 건물 차액 1,000(상각 36개월, 세율 22%), 토지 차액 100(비상각, 세율 22%). 취득 이연법인세부채 = 1,100 x 22% = 242.
  2024 상각 333.33: 잔여 건물 666.67 + 토지 100 = 766.67 x 22% = 168.67, 잔액 169, 세효과 242 - 169 = 73.
  2025 상각 333.33: 잔여 333.33 + 100 = 433.33 x 22% = 95.33, 잔액 95, 세효과 169 - 95 = 74.
  2026 상각 333.33: 잔여 0 + 100 = 100 x 22% = 22, 잔액 22, 세효과 95 - 22 = 73.
  종전 엔진: 세효과 매년 r0(333.33 x 22%) = 73, 잔액 169, 96, 23(V10 차이 1, 1).
  B 2026 단독(이월 없음, 2024~2025 재구성): 잔액 22, 세효과 73.
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key  # noqa: E402


def spec(years=(1, 2, 3)):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    dates = {1: '2024-12-31', 2: '2025-12-31', 3: '2026-12-31'}
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = dates[y]
    n = len(years)
    bal = [['P', '종속기업투자', '종속기업투자', '자산'] + [1500] * n, ['P', '자본금', '자본금', '자본-기타'] + [1500] * n,
           ['S1', '현금', '현금및현금성자산', '자산'] + [1000] * n, ['S1', '유형자산', '유형자산', '자산'] + [0] * n,
           ['S1', '자본금', '자본금', '자본-기타'] + [1000] * n, ['S1', '감가상각비', '판매비와관리비', '비용'] + [0] * n]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['유형자산', '비유동자산', 2, ''], ['종속기업투자', '비유동자산', 3, ''],
            ['영업권', '비유동자산', 4, ''], ['이연법인세부채', '비유동부채', 5, ''], ['자본금', '자본금', 6, ''],
            ['이익잉여금', '이익잉여금', 7, ''], ['판매비와관리비', '판매비와관리비', 8, ''], ['법인세비용', '법인세비용', 9, '']]
    ppa = [['S1', '건물', '유형자산', 1000, '상각', 36, '유형자산', '감가상각비', 0.22],
           ['S1', '토지', '유형자산', 100, '비상각', None, None, None, 0.22]]
    return {'설정': st, '회사': [co('P', '지배'), co('S1', '종속', inv='종속기업투자', acq='2024-01-01', cost=1500, tax=0.22)],
            '취득시 자본': [['S1', '자본금', 1000, '']], '공시계정': disc, '잔액': bal, 'PPA': ppa,
            '개시자본': [[1, '자본금', 1500], [1, '이익잉여금', 0], [1, '비지배지분', 0]] if years[0] == 1 else []}


def tax_pl(R, k):
    return sum(e['amt'] for e in R['periods'][k]['entries'] if e['kind'] == 'PPA상각' and e['acct'] == '법인세비용')


def main():
    ck = Check('PPA 이연법인세 잔액 기준 끝전')
    with tmpdir() as td:
        R, rows, code = run_spec(spec(), os.path.join(td, 'A'))
        ck.true('A verify exit 0(V10 끝전 FAIL 없음)', code == 0, str(fails(rows)[:3]) if rows else str(code))
        for k, (dtl, t) in enumerate([(169, 73), (95, 74), (22, 73)]):
            ck.eq(f'A {2024 + k} 이연법인세부채 {dtl}', key(R, f'BS.이연법인세부채@{k + 1}'), dtl)
            ck.eq(f'A {2024 + k} PPA 세효과(법인세비용 감소) {t}', tax_pl(R, k) if R else None, -t)
            rf = [x for x in R['periods'][k]['dt_rf'] if x['cat'] == 'PPA'] if R else []
            ck.true(f'A {2024 + k} V10 PPA 롤포워드 차이 0', bool(rf) and rf[0]['diff'] == 0, str(rf))
        R, rows, code = run_spec(spec(years=(3,)), os.path.join(td, 'B'))
        ck.true('B 2026 단독(재구성) verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('B 이연법인세부채 22', key(R, 'BS.이연법인세부채@1'), 22)
        ck.eq('B 당기 PPA 세효과 73', tax_pl(R, 0) if R else None, -73)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
