# -*- coding: utf-8 -*-
"""PPA 행 회사코드가 지배기업(또는 종속기업이 아닌 코드)이면 입력 결함 V01.

종전 엔진은 그런 행을 경고 없이 버려 공정가치 차액이 빠진 채 verify exit 0 으로 끝났다.
자료(K-IFRS): P 가 S1 100% 를 1,000 에 취득(S1 자본금 1,000). PPA 시트에 P 토지 100 행(오입력), X9 토지 50 행(없는 코드).
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, Check  # noqa: E402
from _spec import co, run_spec  # noqa: E402


def spec(ppa):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '잔액 기준(마감전/마감후)': '마감전',
          '이익잉여금 계정': '이익잉여금'}
    bal = [['P', '토지', '유형자산', '자산', 500], ['P', '종속기업투자', '종속기업투자', '자산', 1000], ['P', '자본금', '자본금', '자본-기타', 1500],
           ['S1', '현금', '현금및현금성자산', '자산', 1000], ['S1', '자본금', '자본금', '자본-기타', 1000]]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['유형자산', '비유동자산', 2, ''], ['종속기업투자', '비유동자산', 3, ''],
            ['자본금', '자본금', 4, ''], ['이익잉여금', '이익잉여금', 5, '']]
    return {'설정': st, '회사': [co('P', '지배'), co('S1', '종속', inv='종속기업투자', acq='2024-01-01', cost=1000)],
            '취득시 자본': [['S1', '자본금', 1000, '']], '공시계정': disc, '잔액': bal, 'PPA': ppa}


def v01(rows, word):
    return bool(rows) and any(r['code'] == 'V01' and r['result'] == 'FAIL' and word in str(r.get('note', '')) + r['name'] for r in rows)


def main():
    ck = Check('PPA 행 지배기업 코드 V01')
    with tmpdir() as td:
        R, rows, code = run_spec(spec([['P', '토지', '토지', 100, '비상각', None, None, None, None]]), os.path.join(td, 'A'))
        ck.true('지배기업 코드 PPA 행 verify exit 1', code == 1, str(code))
        ck.true('V01 FAIL', bool(rows) and any(r['code'] == 'V01' and r['result'] == 'FAIL' for r in rows))
        ck.true('결함 문구(지배기업)', R is not None and any('PPA' in e and '지배기업' in e for e in R.get('errors', [])), str((R or {}).get('errors')))
        R, rows, code = run_spec(spec([['X9', '토지', '토지', 50, '비상각', None, None, None, None]]), os.path.join(td, 'B'))
        ck.true('없는 회사코드 PPA 행 verify exit 1', code == 1, str(code))
        R, rows, code = run_spec(spec([]), os.path.join(td, 'C'))
        ck.true('PPA 없음 verify exit 0', code == 0, str(code))
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
