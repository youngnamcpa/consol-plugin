# -*- coding: utf-8 -*-
"""사례 러너 KNOWN_DIFF 판정과 원천오류 기록(C-DTX-06, C-DTX-14).

판정 규칙: 불일치 키가 전부 diff_class 원천오류이고 차이(엔진 - 기대값)가 기록 차이와 허용오차 이내면 KNOWN_DIFF(종료 영향 없음).
기록과 달라지면 DIFF 로 승격.
원천오류 근거(손계산, 엔진 모듈을 쓰지 않고 사례 입력에서 직접 계산. 지분율 p, 세율 t, 투자 일시적차이 세율 t_ob)
  U = 상향 보유재고 x 이익률, DTA_U = U x 매입회사 세율, F = PPA 토지 차액, GW = 취득대가 - p x (취득일 자본 + F(1 - t))
  투자 장부 = p x (종속 기말 순자산 + F(1 - t)) + GW - p x (U - DTA_U), 외부차이 DTL = t_ob x (장부 - 취득대가)
  OCI 몫 = t_ob x p x 종속 OCI 누계, 손익 몫 = DTL - OCI 몫
  연결 NI = 지배 NI + 종속 NI - U + DTA_U - 손익 몫, 법인세비용 = 회사 법인세 합 - DTA_U + 손익 몫
기대값 자료는 OCI 몫을 법인세비용에도 넣었으므로 기대값 = 손계산 - 기록 차이 이어야 한다.
"""
import json
import os
import sys
import tempfile

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import Check, tmpdir  # noqa: E402

import consol_cases  # noqa: E402


def hand(spec):
    st = spec['설정']
    P = st['지배기업 회사코드']
    cos = {r[0]: r for r in spec['회사']}
    S = [c for c in cos if c != P][0]
    p, t, cost, t_ob = float(cos[S][5]), float(cos[S][4]), float(cos[S][8]), float(cos[S][16])

    def amt(co, typ=None, disc=None):
        return sum(float(r[5] or 0) for r in spec['잔액'] if r[0] == co and (typ is None or r[3] == typ) and (disc is None or r[2] == disc))
    N = {c: amt(c, '수익') - amt(c, '비용') for c in (P, S)}
    tax_co = amt(P, '비용', '법인세비용') + amt(S, '비용', '법인세비용')
    acq_eq = sum(float(r[2]) for r in spec['취득시 자본'] if r[0] == S)
    u = spec['미실현_재고'][0]
    U = float(u[3]) * float(u[4])
    DTA_U = U * float(cos[u[2]][4])
    F = sum(float(r[3]) for r in spec['PPA'] if r[0] == S)
    GW = cost - p * (acq_eq + F * (1 - t))
    book = p * (amt(S, '자산') - amt(S, '부채') + F * (1 - t)) + GW - p * (U - DTA_U)
    dtl = t_ob * (book - cost)
    pl_part = dtl - t_ob * p * amt(S, '자본-OCI누계')
    return {'PL.연결순이익@2': N[P] + N[S] - U + DTA_U - pl_part, 'PL.법인세비용@2': tax_co - DTA_U + pl_part}


def main():
    C = Check('KNOWN_DIFF 판정, 원천오류 기록')
    dc = consol_cases.diff_classes()
    with tmpdir() as T:
        for cid in ('C-DTX-06', 'C-DTX-14'):
            meta, spec, exp = consol_cases.load_case(cid)
            tol = float(meta['tolerance']['value'])
            r = consol_cases.one(cid, os.path.join(T, cid))
            C.true(f'{cid} 판정 KNOWN_DIFF', r['verdict'] == 'KNOWN_DIFF', r['verdict'] + ' ' + r.get('msg', ''))
            bad = {x['key']: x for x in r['rows'] if not x['ok']}
            C.true(f'{cid} 불일치 키 = 원천오류 기록 키', set(bad) == {k for k, v in dc[cid].items() if v[0] == '원천오류'}, str(sorted(bad)))
            h = hand(spec)
            for k, v in h.items():
                C.eq(f'{cid} {k} 엔진 = 손계산', bad[k]['got'], v, tol)
                C.eq(f'{cid} {k} 기대값 + 기록 차이 = 손계산', exp['keys'][k] + dc[cid][k][2], v, tol)
            # 기록과 다른 차이면 DIFF 로 승격
            row = dict(bad['PL.연결순이익@2'])
            C.true(f'{cid} 기록 차이 이내 known_ok', consol_cases.known_ok(cid, dict(row), tol, dc))
            dc2 = json.loads(json.dumps(dc))
            dc2[cid]['PL.연결순이익@2'][2] += 10 * tol + 100
            C.true(f'{cid} 기록과 다르면 known_ok 거짓', not consol_cases.known_ok(cid, dict(row), tol, dc2))
            with tempfile.NamedTemporaryFile('w', suffix='.json', delete=False, encoding='utf-8') as fh:
                json.dump(dc2, fh, ensure_ascii=False)
            keep = consol_cases.DIFFCLS
            try:
                consol_cases.DIFFCLS = fh.name
                r2 = consol_cases.one(cid, os.path.join(T, cid + '_x'))
            finally:
                consol_cases.DIFFCLS = keep
                os.remove(fh.name)
            C.true(f'{cid} 기록과 다르면 DIFF 승격', r2['verdict'] == 'DIFF', r2['verdict'])
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
