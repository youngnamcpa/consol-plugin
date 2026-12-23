# -*- coding: utf-8 -*-
"""테스트 공용: 입력 폴더 채우기, 엔진 실행(엑셀 렌더 없이), 검증 실행.

임시 폴더는 시스템 임시 경로에 만들고 테스트가 끝나면 지운다. 스킬 폴더에는 아무것도 남기지 않는다.
"""
import contextlib
import io
import json
import os
import sys
import tempfile

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
SKILL = os.path.dirname(SCRIPTS)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

import consol_engine  # noqa: E402
import consol_io  # noqa: E402
import consol_model  # noqa: E402
import verify_consol  # noqa: E402
from run_consol import meta_of  # noqa: E402

M = 1_000_000


def tmpdir():
    return tempfile.TemporaryDirectory(prefix='consol_test_')


def fill(ws, rows, start=2):
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            ws.cell(i, j).value = v


def set_settings(path, kv):
    wb = openpyxl.load_workbook(path)
    ws = wb['설정']
    for r in range(2, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if k in kv:
            ws.cell(r, 2).value = kv[k]
    wb.save(path)


def set_company(path, code, col, value):
    """00_연결구조 회사 시트에서 회사코드 행의 col(1부터) 칸을 바꾼다."""
    wb = openpyxl.load_workbook(path)
    ws = wb['회사']
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == code:
            ws.cell(r, col).value = value
    wb.save(path)


def run_engine(inp, work):
    """엔진 계산과 검증. 반환 (result dict, verify rows, verify exit, states)."""
    os.makedirs(work, exist_ok=True)
    raw = consol_io.read_folder(inp)
    m = consol_model.build(raw)
    results, states = consol_engine.compute(m)
    R = dict(meta=meta_of(m), periods=results, errors=m.errors, assumptions=m.assumptions,
             requests=list(dict.fromkeys(tuple(x) for x in m.requests)))
    rj = os.path.join(work, 'result.json')
    with open(rj, 'w', encoding='utf-8') as fh:
        fh.write(consol_engine.dumps(R))
    vr = os.path.join(work, 'verify.json')
    with contextlib.redirect_stdout(io.StringIO()):
        code = verify_consol.main(rj, vr, inp)
    for d, st in states.items():
        with open(os.path.join(work, f'연결이월_{d.isoformat()}.json'), 'w', encoding='utf-8') as fh:
            fh.write(consol_engine.dumps(consol_engine.carry_json(m, st)))
    with open(os.path.join(work, 'input_path.txt'), 'w', encoding='utf-8') as fh:
        fh.write(os.path.abspath(inp))      # 렌더가 원천 시트를 복사할 입력 폴더(run_consol 의 inp 와 같은 역할)
    R = json.load(open(rj, encoding='utf-8'))
    rows = json.load(open(vr, encoding='utf-8'))['rows']
    return R, rows, code


def input_of(work):
    """run_engine 이 남긴 입력 폴더 경로(없으면 None)."""
    p = os.path.join(work, 'input_path.txt')
    return open(p, encoding='utf-8').read().strip() if os.path.exists(p) else None


def fails(rows):
    return [f"{r['code']} {r['name']} = {r['value']}" for r in rows if r['result'] == 'FAIL']


class Check:
    """assert 대신 모아서 보고하고 실패 수로 exit 한다 (G2 는 마지막 줄을 보여 준다)."""

    def __init__(self, name):
        self.name, self.n, self.bad = name, 0, []

    def eq(self, label, got, exp, tol=0.5):
        self.n += 1
        if got is None or exp is None or abs(got - exp) > tol:
            self.bad.append(f'{label}: 엔진 {got} 기대 {exp}')

    def true(self, label, cond, detail=''):
        self.n += 1
        if not cond:
            self.bad.append(f'{label} {detail}'.strip())

    def done(self):
        for b in self.bad:
            print('  FAIL', b)
        print(f'{self.name}: {self.n}건 중 실패 {len(self.bad)}건')
        return 1 if self.bad else 0
