# -*- coding: utf-8 -*-
"""염가매수차익 전용 공시 줄(K-IFRS 손익계산서, 일반기업회계기준 영업외수익 잎 줄)과 기대값 키 PL.염가매수차익.

종전 결함: 엔진이 염가매수차익 계정을 공시계정 '기타수익' 으로 만들어 기타수익 줄에 접혔고, PL.염가매수차익 키가 값을 찾지 못했다.
사례 _case_small.py 를 지분율 100%, 취득대가 250 으로(단위 M). 정답(손계산)
  염가매수차익 = 취득일 순자산 300 x 100% - 250 = 50 (취득 회계연도 2024 손익)
  2024 연결순이익 = 지배 50 + 종속 35 + 50 = 135, 기타수익 줄 없음
  2025 말 연결 이익잉여금 = 지배 190 + (종속 마감후 265 - 200) + 50 = 305
"""
import os
import re
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _case_small import build, render_gate  # noqa: E402

import openpyxl  # noqa: E402
import expected_keys  # noqa: E402

GAAP = '일반기업회계기준'


def col_a(path, prefix):
    wb = openpyxl.load_workbook(path)
    ws = wb[next(n for n in wb.sheetnames if n.startswith(prefix))]
    return [re.sub(r'^(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|\d+|\(\d+\))\.?\s+', '', str(ws.cell(r, 1).value or '').strip()) for r in range(1, ws.max_row + 1)]


def main():
    C = Check('염가매수차익 전용 줄')
    bargain = (300 - 250) * M
    with tmpdir() as T:
        w = os.path.join(T, 'wk')
        R, rows, code = run_engine(build(os.path.join(T, 'k'), p=1.0, cost=250 * M), w)
        C.true('K-IFRS verify exit 0', code == 0, '; '.join(fails(rows))[:400])
        pl = R['periods'][0]['fs']['pl']
        C.true('손익 줄 구분 염가매수차익', any(x['cls'] == '염가매수차익' and x['disc'] == '염가매수차익' for x in pl), str(pl))
        C.eq('PL.염가매수차익@1', expected_keys.get(R, 'PL.염가매수차익@1'), bargain)
        C.true('PL.기타수익@1 없음(접히지 않음)', expected_keys.get(R, 'PL.기타수익@1') is None)
        C.eq('PL.연결순이익@1', expected_keys.get(R, 'PL.연결순이익@1'), 135 * M)
        C.eq('BS.이익잉여금@2', expected_keys.get(R, 'BS.이익잉여금@2'), 305 * M)
        rg, out = render_gate(w, os.path.join(T, 'k.xlsx'))
        C.true('K-IFRS 공시PL 염가매수차익 줄', '염가매수차익' in col_a(out, '공시PL'))
        if rg is not None:
            C.true('K-IFRS 렌더 게이트 exit 0', rg[0] == 0, rg[1].strip().splitlines()[-1] if rg[1] else '')

        wg = os.path.join(T, 'wg')
        Rg, rows_g, code_g = run_engine(build(os.path.join(T, 'g'), p=1.0, cost=250 * M, std=GAAP), wg)
        C.true('일반기준 verify exit 0', code_g == 0, '; '.join(fails(rows_g))[:400])
        lv = Rg['periods'][0]['fs']['form']['pl']['leaves'].get('영업외수익', [])
        C.true('일반기준 영업외수익 잎 줄 염가매수차익', ['염가매수차익', bargain] in [list(x) for x in lv], str(lv))
        C.eq('일반기준 연결순이익 = K-IFRS', Rg['periods'][0]['fs']['ni'], 135 * M)
        rg, out = render_gate(wg, os.path.join(T, 'g.xlsx'))
        C.true('일반기준 공시PL 염가매수차익 잎 줄', '염가매수차익' in col_a(out, '공시PL'))
        if rg is not None:
            C.true('일반기준 렌더 게이트 exit 0', rg[0] == 0, rg[1].strip().splitlines()[-1] if rg[1] else '')
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
