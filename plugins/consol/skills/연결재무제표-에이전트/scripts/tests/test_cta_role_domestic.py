# -*- coding: utf-8 -*-
"""기능통화가 표시통화(원화)와 같은 회사가 해외사업환산손익 역할 계정명으로 자기 장부 OCI 를 가진 경우.

종전 결함: V09 독립 재계산이 해외종속기업 환산차이만 더해, 회사 장부의 같은 이름 계정 잔액만큼 FAIL 했고,
환산차이 롤포워드도 회사 장부 기초 잔액이 빠져 FAIL 했다.
수정: 그 잔액은 회사 장부 일반 기타포괄손익(재분류 대상)으로 보고, V09 재계산에 지배기업은 잔액 전액, 국내 종속기업은
취득 후 변동의 지배 몫을 더한다. 환산차이 롤포워드는 생략(INFO)하고 자본변동표 V12 로 대사한다.
사례(_case_small.py, 단위 M, p = 0.6): 종속 S 의 OCI 계정(2024 15, 2025 0)을 해외사업환산손익 계정명으로 바꾸고,
지배기업 P 장부에 같은 계정 7(두 연도, 기타금융자산 7 로 대차)을 둔다(개시자본 OCI 7).
손계산: 연결 기타포괄손익누계액 2024 = 7 + 0.6 x 15 = 16, 2025 = 7 + 0.6 x 0 = 7. 비지배지분 2024 = 0.4 x 350 = 140
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _case_small import build  # noqa: E402
from _case_mini import bs, vfail  # noqa: E402

import openpyxl  # noqa: E402


def main():
    C = Check('원화 회사 해외사업환산손익 역할 계정 = 일반 OCI')
    with tmpdir() as T:
        f = build(os.path.join(T, 'in'))
        p1 = os.path.join(f, '01_회사별.xlsx')
        wb = openpyxl.load_workbook(p1)
        ws = wb['잔액']
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 2).value == '금융자산평가이익':
                ws.cell(r, 2).value = '해외사업환산손익'
        ws.append(('P', '해외사업환산손익', '기타포괄손익누계액', '자본-OCI누계', 7 * M, 7 * M))
        ws.append(('P', '해외지점순자산', '기타금융자산', '자산', 7 * M, 7 * M))
        wb.save(p1)
        p0 = os.path.join(f, '04_전기연결', '개시자본.xlsx')
        wb = openpyxl.load_workbook(p0)
        wb['개시자본'].append((1, '기타포괄손익누계액', 7 * M))
        wb.save(p0)
        R, rows, code = run_engine(f, os.path.join(T, 'w'))
        C.true('verify exit 0', code == 0, '; '.join(fails(rows))[:400])
        C.true('V09 FAIL 없음', not vfail(rows, 'V09'), '; '.join(vfail(rows, 'V09')))
        C.true('V09 독립 재계산 PASS 2건', sum(1 for r in rows if r['code'] == 'V09' and r['result'] == 'PASS') == 2)
        C.true('V09 롤포워드 생략 INFO', any(r['code'] == 'V09' and r['result'] == 'INFO' for r in rows))
        C.true('INFO 가정 행(P, S)', {a[1] for a in R['assumptions'] if a[0] == '해외사업환산손익'} == {'P', 'S'})
        C.eq('2024 기타포괄손익누계액', bs(R, 0, '기타포괄손익누계액'), 16 * M)
        C.eq('2025 기타포괄손익누계액', bs(R, 1, '기타포괄손익누계액'), 7 * M)
        C.eq('2024 비지배지분', R['periods'][0]['fs']['nci']['close'], 140 * M)
        C.true('V12 FAIL 없음', not vfail(rows, 'V12'), '; '.join(vfail(rows, 'V12')))
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
