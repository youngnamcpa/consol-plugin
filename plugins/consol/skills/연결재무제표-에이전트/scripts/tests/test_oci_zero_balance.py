# -*- coding: utf-8 -*-
"""국내 종속기업 OCI 누계 잔액이 0 이 되는 기간(금융자산 처분 후 이익잉여금 직접 대체).

종전 결함: 환산 단계가 잔액 0(공란) 자본 계정을 '기초에는 있으나 기준일에 없음' 입력 결함(V01)으로 처리했고,
OCI 감소분과 이익잉여금 직접 대체분의 비지배 몫이 배분되지 않아 V07·V12 가 FAIL 했다.
사례는 _case_small.py. 정답은 아래 손계산 식(지분율 p, 비지배율 n = 1 - p, 단위 M).
  2024 말 비지배지분 = n x (300 + 35 + 15), 2025 말 = n x 365 (종속 순자산)
  2025 연결순이익 = 40 - p x 10 + 20, 비지배 순이익 = n x 20
  2025 말 연결 이익잉여금(마감후) = 지배 190 + p x (종속 마감후 이익잉여금 265 - 취득일 200), OCI = 0
  자본변동표 2025: OCI 발생(지배) p x 5, 대체 OCI -p x 20 / 이익잉여금 +p x 20, 비지배 OCI n x 5. 포괄손익 OCI 합계 5
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _case_small import build  # noqa: E402

import openpyxl  # noqa: E402


def check_case(C, T, tag, p, cost):
    n = 1 - p
    R, rows, code = run_engine(build(os.path.join(T, f'in_{tag}'), p=p, cost=cost), os.path.join(T, f'w_{tag}'))
    C.true(f'[{tag}] verify exit 0', code == 0, '; '.join(fails(rows))[:400])
    C.true(f'[{tag}] V01 입력 결함 없음', not R['errors'], '; '.join(R['errors'])[:300])
    f1, f2 = R['periods'][0]['fs'], R['periods'][1]['fs']
    C.eq(f'[{tag}] 2024 비지배지분', f1['nci']['close'], n * 350 * M)
    C.eq(f'[{tag}] 2024 OCI', next(x['amt'] for x in f1['bs'] if x['disc'] == '기타포괄손익누계액'), p * 15 * M)
    C.eq(f'[{tag}] 2025 연결순이익', f2['ni'], (60 - 10 * p) * M)
    C.eq(f'[{tag}] 2025 비지배 순이익', f2['nci_ni'], n * 20 * M)
    C.eq(f'[{tag}] 2025 비지배지분', f2['nci']['close'], n * 365 * M)
    C.eq(f'[{tag}] 2025 이익잉여금', next(x['amt'] for x in f2['bs'] if x['disc'] == '이익잉여금'), (190 + 65 * p) * M)
    C.eq(f'[{tag}] 2025 OCI 잔액 0', next((x['amt'] for x in f2['bs'] if x['disc'] == '기타포괄손익누계액'), 0), 0)
    mv = f2['ce']['mv']
    C.eq(f'[{tag}] 자본변동표 OCI 발생(지배)', mv['oci']['기타포괄손익누계액'], p * 5 * M)
    C.eq(f'[{tag}] 자본변동표 대체 OCI', mv['transfer']['기타포괄손익누계액'], -p * 20 * M)
    C.eq(f'[{tag}] 자본변동표 대체 이익잉여금', mv['transfer']['이익잉여금'], p * 20 * M)
    C.eq(f'[{tag}] 자본변동표 비지배 OCI', mv['oci']['NCI'], n * 5 * M)
    C.eq(f'[{tag}] 포괄손익 OCI 합계', f2['ci']['oci_total'], 5 * M)
    for x in ('V07', 'V12'):
        C.true(f'[{tag}] {x} FAIL 없음', not [r for r in rows if r['code'] == x and r['result'] == 'FAIL'])


def main():
    C = Check('국내 종속 OCI 잔액 0, 이익잉여금 직접 대체')
    with tmpdir() as T:
        check_case(C, T, '60%', 0.6, 250 * M)
        check_case(C, T, '100%', 1.0, 400 * M)
        # 잔액 행 자체가 없는 자본 계정은 여전히 입력 결함
        f = build(os.path.join(T, 'in_bad'), oci_row=False, extra_acq_equity=[('S', '기타자본항목', 5 * M, '')])
        wb = openpyxl.load_workbook(os.path.join(f, '01_회사별.xlsx'))     # 계정은 지배기업 행으로만 등록(S 행 없음)
        ws = wb['잔액']
        ws.append(('P', '기타자본항목', '자본금', '자본-기타', 0, 0))
        wb.save(os.path.join(f, '01_회사별.xlsx'))
        R, rows, code = run_engine(f, os.path.join(T, 'w_bad'))
        C.true('잔액 행 없는 자본 계정 V01', any('잔액 행이 없음' in e for e in R['errors']), '; '.join(R['errors'])[:300])
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
