# -*- coding: utf-8 -*-
"""영업권 손상 입력(U11): 03_PPA 영업권손상 시트(기준일별 회계연도 누계 손상차손, 환입 거부), V17 손상 항, 현금흐름 비현금 조정.

자료(국내, 세율 0, 마감전). P 가 2023-01-01 S1 80% 를 1,000 에 취득. S1 취득일 자본금 1,000. 영업권 = 1,000 - 80% x 1,000 = 200.
  S1 순이익 2024 100, 2025 100(현금 증가). 첫 기준일 전 취득이라 개시는 재구성.
  A K-IFRS, 2025 손상차손 50: 2024 연결순이익 100, 영업권 200. 2025 연결순이익 50, 비지배 귀속 20(손상은 지배 귀속), 지배 30,
    영업권 150, 비지배지분 = 20% x 1,200 = 240, 이익잉여금 = 80 + 30 = 110.
    현금흐름: 당기순이익 50, 영업권손상차손 조정 +50, 영업활동 100, 기말현금 1,700.
  B 2026 추가(손상 입력 없음): 영업권 150 유지(손상 환입 없음), 연결순이익 = S1 100.
  C 환입(음수) 입력, D 손상액 > 영업권 잔액: V01.
  E 일반기업회계기준, 영업권 내용연수 5년(월할): 2023·2024·2025 상각 각 40, 2025 기말 손상 20.
    2025 영업권 = 200 - 120 - 20 = 60, 연결순이익 = 100 - 40 - 20 = 40.
    2026 상각 = 60 / 남은 24개월 x 12 = 30, 영업권 30.
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key, GAAP_KEY  # noqa: E402


def spec(years=(1, 2), imp=None, gaap=False):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    if gaap:
        st[GAAP_KEY] = '일반기업회계기준'
    for i, y in enumerate(years, 1):
        st[f'기준일{i}'] = f'{2023 + y}-12-31'
    n = len(years)
    bal = [['P', '현금', '현금및현금성자산', '자산'] + [500] * n, ['P', '종속기업투자', '종속기업투자', '자산'] + [1000] * n,
           ['P', '자본금', '자본금', '자본-기타'] + [1500] * n, ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + [0] * n,
           ['S1', '현금', '현금및현금성자산', '자산'] + [1000 + 100 * y for y in years],
           ['S1', '자본금', '자본금', '자본-기타'] + [1000] * n,
           ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금'] + [100 * (y - 1) for y in years],
           ['S1', '매출', '매출액', '수익'] + [100] * n]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['영업권', '비유동자산', 3, ''],
            ['자본금', '자본금', 4, ''], ['이익잉여금', '이익잉여금', 5, ''], ['매출액', '매출액', 6, '']]
    cf = []
    for i, y in enumerate(years, 1):
        cf += [['P', i, '기초현금', '', '기초현금', 500, '', ''], ['P', i, '영업', '당기순이익', '당기순이익', 0, '당기순이익', ''],
               ['S1', i, '기초현금', '', '기초현금', 1000 + 100 * (y - 1), '', ''],
               ['S1', i, '영업', '당기순이익', '당기순이익', 100, '당기순이익', '']]
    c1 = co('S1', '종속', share=0.8, inv='종속기업투자', acq='2023-01-01', cost=1000, gw_life=5 if gaap else None)
    return {'설정': st, '회사': [co('P', '지배'), c1], '취득시 자본': [['S1', '자본금', 1000, '']], '공시계정': disc, '잔액': bal,
            'CF': cf, '영업권손상': imp or []}


def main():
    ck = Check('영업권 손상 입력(U11)')
    with tmpdir() as td:
        R, rows, code = run_spec(spec(imp=[['S1', 2, 50, None, '']]), os.path.join(td, 'A'))
        ck.true('A verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('A 2024 영업권 200', key(R, 'BS.영업권@1'), 200)
        ck.eq('A 2024 연결순이익 100', key(R, 'PL.연결순이익@1'), 100)
        ck.eq('A 2025 영업권 150', key(R, 'BS.영업권@2'), 150)
        ck.eq('A 2025 연결순이익 50', key(R, 'PL.연결순이익@2'), 50)
        ck.eq('A 2025 비지배 귀속 20', key(R, 'PL.비지배귀속@2'), 20)
        ck.eq('A 2025 지배 귀속 30', key(R, 'PL.지배귀속@2'), 30)
        ck.eq('A 2025 비지배지분 240', key(R, 'BS.비지배지분@2'), 240)
        ck.eq('A 2025 이익잉여금 110', key(R, 'BS.이익잉여금@2'), 110)
        ck.eq('A 2025 손상 분개 영업권 -50', key(R, 'ENTRY.영업권손상.영업권@2'), -50)
        ck.eq('A 2025 현금흐름 영업권손상차손 조정 50', key(R, 'CFL.영업권손상차손@2'), 50)
        ck.eq('A 2025 영업활동 100', key(R, 'CF.영업@2'), 100)
        ck.eq('A 2025 기말현금 1,700', key(R, 'CF.기말현금@2'), 1700)
        v17 = [r for r in rows if r['code'] == 'V17' and r['k'] == 1]
        ck.true('A 2025 V17 롤포워드·독립 재계산 PASS', len(v17) == 2 and all(r['result'] == 'PASS' for r in v17), str(v17))
        ck.true('A 2024 V17 없음(손상 전 K-IFRS 결과 불변)', not any(r['code'] == 'V17' and r['k'] == 0 for r in rows), '')
        R, rows, code = run_spec(spec(years=(1, 2, 3), imp=[['S1', 2, 50, None, '']]), os.path.join(td, 'B'))
        ck.true('B 3개년 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('B 2026 영업권 150(이월, 환입 없음)', key(R, 'BS.영업권@3'), 150)
        ck.eq('B 2026 연결순이익 100', key(R, 'PL.연결순이익@3'), 100)
        ck.eq('B 2026 이익잉여금 110 + 80', key(R, 'BS.이익잉여금@3'), 190)
        for tag, imp in (('C 환입', [['S1', 2, -10, None, '']]), ('D 잔액 초과', [['S1', 2, 250, None, '']])):
            R, rows, code = run_spec(spec(imp=imp), os.path.join(td, tag[0]))
            ck.true(f'{tag} V01', code == 1 and rows and any(r['code'] == 'V01' and r['result'] == 'FAIL' and '영업권손상' in r['note'] for r in rows),
                    str(code))
        R, rows, code = run_spec(spec(years=(1, 2, 3), imp=[['S1', 2, 20, None, '']], gaap=True), os.path.join(td, 'E'))
        ck.true('E 일반기준 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('E 2024 영업권 120', key(R, 'BS.영업권@1'), 120)
        ck.eq('E 2025 영업권 60', key(R, 'BS.영업권@2'), 60)
        ck.eq('E 2025 연결순이익 40', key(R, 'PL.연결순이익@2'), 40)
        ck.eq('E 2026 영업권 30', key(R, 'BS.영업권@3'), 30)
        ck.eq('E 2026 연결순이익 70', key(R, 'PL.연결순이익@3'), 70)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
