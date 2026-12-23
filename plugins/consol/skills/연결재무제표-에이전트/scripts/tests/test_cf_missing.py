# -*- coding: utf-8 -*-
"""현금흐름 입력이 없는 실행과 렌더 빈 구간.

종전 결함
  1. 회사 CF 를 넣지 않으면 '현금 증감 전액 기타 영업' 가정이 V11(CF 당기순이익 = 연결 순이익)과 충돌해 손익 있는 기간이 항상 FAIL
  2. 렌더: 부채가 없으면 공시BS 부채총계 칸이 빈 수식('='), 활동이 빈 현금흐름 구간(예 재무활동 없음)은 합계 SUM 범위가
     자기 행을 포함해 순환 참조
정답(손계산, 단위 M, 사례 _case_small.py p = 0.6)
  CF 없음: 연결 현금흐름표 미작성(V11 INFO, FAIL 0), 재무상태표·손익 값은 CF 를 넣은 실행과 같음
  CF 있음: 기말현금 2024 = (750 - 250) + 135 = 635, 2025 = 540 + 200 = 740. 2025 영업 = 연결순이익 54 + 배당 지급(비지배) -4 = 50,
           투자 = 55, 재무 = 0 (구간 비어 있음). 2024 투자 = -250 + 취득 현금 100 = -150
  2024 만 CF 없음: 2024 미작성, 2025 기초현금 = 2024 말 재무상태표 현금 635 (V14)
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _case_small import build, render_gate  # noqa: E402

import openpyxl  # noqa: E402


def strip(P):
    return {k: P[k] for k in ('cons', 'fs', 'entries')}


def sheet(path, prefix):
    wb = openpyxl.load_workbook(path)
    return wb[next(n for n in wb.sheetnames if n.startswith(prefix))]


def main():
    C = Check('현금흐름 입력 없음, 렌더 빈 구간')
    with tmpdir() as T:
        # CF 있음
        wa = os.path.join(T, 'wa')
        Ra, rows_a, code_a = run_engine(build(os.path.join(T, 'a'), with_cf=True), wa)
        C.true('CF 있음 verify exit 0', code_a == 0, '; '.join(fails(rows_a))[:400])
        cf1, cf2 = Ra['periods'][0]['cf'], Ra['periods'][1]['cf']
        C.true('CF 있음 연결 CF 작성', not cf1.get('omitted') and not cf2.get('omitted'))
        C.eq('2024 기말현금', cf1['closing'], 635 * M)
        C.eq('2025 기말현금', cf2['closing'], 740 * M)
        C.eq('2024 투자활동', cf1['acts']['투자'], -150 * M)
        C.eq('2025 영업활동', cf2['acts']['영업'], 50 * M)
        C.eq('2025 투자활동', cf2['acts']['투자'], 55 * M)
        C.eq('2025 재무활동(빈 구간)', cf2['acts']['재무'], 0)
        C.true('V11 PASS 만', all(r['result'] == 'PASS' for r in rows_a if r['code'] == 'V11'))
        rg, out_a = render_gate(wa, os.path.join(T, 'a.xlsx'))
        if rg is not None:
            C.true('CF 있음, 부채 없음, 재무활동 빈 구간 렌더 게이트 exit 0', rg[0] == 0, rg[1].strip().splitlines()[-1] if rg[1] else '')
        ws = sheet(out_a, '공시BS')
        f = [c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('=')]
        C.true('공시BS 빈 수식 없음', '=' not in f, str([x for x in f if x == '='][:3]))

        # CF 없음
        wb_ = os.path.join(T, 'wb')
        Rb, rows_b, code_b = run_engine(build(os.path.join(T, 'b'), with_cf=False), wb_)
        C.true('CF 없음 verify exit 0', code_b == 0, '; '.join(fails(rows_b))[:400])
        C.true('CF 없음 연결 CF 미작성', all(P['cf'].get('omitted') for P in Rb['periods']))
        v11 = [r for r in rows_b if r['code'] == 'V11']
        C.true('CF 없음 V11 INFO 만(기간별 1건)', len(v11) == 2 and all(r['result'] == 'INFO' for r in v11), str([r['result'] for r in v11]))
        C.true('CF 없음 재무제표 값 = CF 있음', all(strip(a) == strip(b) for a, b in zip(Ra['periods'], Rb['periods'])))
        C.true('CF 없음 재요청 목록', any('현금흐름' in str(x[0]) for x in Rb['requests']))
        rg, out_b = render_gate(wb_, os.path.join(T, 'b.xlsx'))
        if rg is not None:
            C.true('CF 없음 렌더 게이트 exit 0', rg[0] == 0, rg[1].strip().splitlines()[-1] if rg[1] else '')
        vals = [c.value for row in sheet(out_b, '공시CF').iter_rows() for c in row if isinstance(c.value, str)]
        C.true('공시CF "현금흐름 입력 없음" 표시', any('현금흐름 입력 없음' in v for v in vals))
        C.true('공시CF 수식 없음', not any(v.startswith('=') for v in vals))

        # 2024 만 CF 없음
        wc = os.path.join(T, 'wc')
        Rc, rows_c, code_c = run_engine(build(os.path.join(T, 'c'), with_cf=True, cf_periods=(2,)), wc)
        C.true('2024 만 CF 없음 verify exit 0', code_c == 0, '; '.join(fails(rows_c))[:400])
        C.true('2024 미작성, 2025 작성', Rc['periods'][0]['cf'].get('omitted') and not Rc['periods'][1]['cf'].get('omitted'))
        v14 = [r for r in rows_c if r['code'] == 'V14' and '현금' in r['name']]
        C.true('V14 기초 현금 = 전기말 재무상태표 현금 PASS', len(v14) == 1 and v14[0]['result'] == 'PASS', str(v14))
        C.eq('2025 기말현금(2024 미작성)', Rc['periods'][1]['cf']['closing'], 740 * M)
        rg, _ = render_gate(wc, os.path.join(T, 'c.xlsx'))
        if rg is not None:
            C.true('기간 일부 CF 없음 렌더 게이트 exit 0', rg[0] == 0, rg[1].strip().splitlines()[-1] if rg[1] else '')
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
