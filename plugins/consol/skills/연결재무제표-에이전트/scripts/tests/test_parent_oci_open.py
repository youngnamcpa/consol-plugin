# -*- coding: utf-8 -*-
"""첫 기간(전기 이월 없음) 지배기업 OCI 변동: 04 개시자본을 넣으면 지배기업 기초 OCI 누계를 거기서 얻는다.

종전 엔진은 지배기업 기초 OCI 를 전기 이월(parent_eq)에서만 알았다. 개시자본을 넣어도 지배기업 OCI 변동이 포괄손익·자본변동표에서
빠져 V12(OCI 기초 + 변동 - 기말) FAIL, V13 지배기업 기초 OCI 미상 REVIEW 가 남았다.
자료(K-IFRS, 국내, 마감전, 손익 없음). 지배기업 P 는 공정가치 금융자산 300, OCI 누계(금융자산평가손익누계) 기말 80.
  A 당기 취득: P 가 2024-01-01 S1 100% 를 500 에 취득(S1 자본금 500). 개시자본 자본금 1,000, OCI 50, 비지배 0.
     지배기업 기초 OCI = 개시자본 OCI 50. 당기 OCI(지배) = 80 - 50 = 30, 기말 OCI 80.
  B 전기 취득(재구성): P 가 2023-01-01 S1 80% 를 400 에 취득(S1 취득일 자본금 500). S1 기말 OCI 20(재구성은 기초도 20 으로 봄).
     비지배 = 20% x 520 = 104. 연결 기초 OCI = 지배기업 50 + 80% x 20 = 66 (개시자본 OCI 66, 비지배 104).
     지배기업 기초 OCI = 66 - (S1 열 20 - 개시분개 비지배 몫 4) = 50. 당기 OCI(지배) = 30, 기말 OCI = 80 + 16 = 96.
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key  # noqa: E402

OCI = '금융자산평가손익누계'


def spec(case):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '잔액 기준(마감전/마감후)': '마감전',
          '이익잉여금 계정': '이익잉여금'}
    inv = 500 if case == 'A' else 400
    bal = [['P', '현금', '현금및현금성자산', '자산', 1000 + 80 - 300 - inv], ['P', '금융자산', '기타금융자산', '자산', 300],
           ['P', '종속기업투자', '종속기업투자', '자산', inv], ['P', '자본금', '자본금', '자본-기타', 1000],
           ['P', OCI, OCI, '자본-OCI누계', 80]]
    if case == 'A':
        bal += [['S1', '현금', '현금및현금성자산', '자산', 500], ['S1', '자본금', '자본금', '자본-기타', 500]]
        c1 = co('S1', '종속', inv='종속기업투자', acq='2024-01-01', cost=500)
        oe = [[1, '자본금', 1000], [1, '이익잉여금', 0], [1, OCI, 50], [1, '비지배지분', 0]]
    else:
        bal += [['S1', '현금', '현금및현금성자산', '자산', 520], ['S1', '자본금', '자본금', '자본-기타', 500], ['S1', OCI, OCI, '자본-OCI누계', 20]]
        c1 = co('S1', '종속', share=0.8, inv='종속기업투자', acq='2023-01-01', cost=400)
        oe = [[1, '자본금', 1000], [1, '이익잉여금', 0], [1, OCI, 66], [1, '비지배지분', 104]]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['기타금융자산', '비유동자산', 2, ''], ['종속기업투자', '비유동자산', 3, ''],
            ['영업권', '비유동자산', 4, ''], ['자본금', '자본금', 5, ''], ['이익잉여금', '이익잉여금', 6, ''], [OCI, '기타포괄손익누계액', 7, '']]
    return {'설정': st, '회사': [co('P', '지배'), c1], '취득시 자본': [['S1', '자본금', 500, '']], '공시계정': disc, '잔액': bal,
            '개시자본': oe}


def main():
    ck = Check('첫 기간 지배기업 OCI 변동(개시자본)')
    with tmpdir() as td:
        for case, close in (('A', 80), ('B', 96)):
            R, rows, code = run_spec(spec(case), os.path.join(td, case))
            ck.true(f'{case} verify exit 0(V12 FAIL 없음)', code == 0, str(fails(rows)[:3]) if rows else str(code))
            ck.true(f'{case} V13 지배기업 기초 OCI 미상 REVIEW 없음', bool(rows) and not any(r['code'] == 'V13' and r['result'] == 'REVIEW' for r in rows))
            ck.eq(f'{case} 기타포괄손익(지배) 30', key(R, 'OCI.지배귀속@1'), 30)
            ck.eq(f'{case} 총포괄손익 30', key(R, 'OCI.총포괄손익@1'), 30)
            ck.eq(f'{case} 기말 OCI 누계 {close}', key(R, f'BS.{OCI}@1'), close)
            ck.eq(f'{case} 자본변동표 OCI 기초 {close - 30}', key(R, f'CE.{OCI}_기초@1'), close - 30)
        R, rows, code = run_spec(dict(spec('A'), 개시자본=[]), os.path.join(td, 'C'))
        ck.true('C 개시자본 없음: 종전처럼 V13 지배기업 기초 OCI 미상 REVIEW', bool(rows) and any(r['code'] == 'V13' and r['result'] == 'REVIEW' for r in rows))
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
