# -*- coding: utf-8 -*-
"""최초 연결(전기 연결 이월 자료 없음) 개시 재구성.

  - 설립형 종속기업(회사 시트 비고 '설립'): 영업권·공정가치 차액 없이 출자금과 설립 시 자본 상계. 차이나 차액 행이 있으면 정중한 검토 항목
  - 첫 기간 전 지분변동(국내 유상증자·추가취득): 이벤트일로 나눈 구간 재구성, 자본거래 차액 개시 누계가 V18 기초 누계로 이어짐
  - 해외 종속기업 자본 환율 이력(05_환율 자본환율 시트): 취득일 환율, 전기말 환율, 연도별 이익잉여금 증감 환율
  - 개시 확인 표(결과 open_chk): 재구성 기간에만, 문구 금지 표현 없음
  - 비교 전기 연속성: 두 기간 실행의 1기 이월 JSON 으로 2기만 단독 실행한 결과 = 두 기간 실행의 2기
기대 금액은 사례 expected.json(scripts/case_oracle_open.py 독립 손계산).
"""
import copy
import json
import os
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from _util import Check, fails, run_engine, tmpdir, SCRIPTS  # noqa: E402

import consol_cases  # noqa: E402
import case_oracle_open as O  # noqa: E402

BAN = ('누락', '재요청', '임의값', 'FAIL', 'REVIEW', 'PASS', '0 이어야 함', '->', '=>', '→', '—', '–', '/', '_', 'json', 'JSON')
PERIOD_SHEETS = ('채권채무', '수익비용', '미실현_재고', '배당', 'CF내부거래', '수기조정', '환율', 'CF')


def spec_of(cid):
    meta, spec, exp = consol_cases.load_case(cid)
    return spec, exp


def run(T, spec, name):
    inp = consol_cases.materialize(spec, os.path.join(T, name, 'in'))
    R, rows, code = run_engine(inp, os.path.join(T, name, 'w'))
    return R, rows, code, os.path.join(T, name, 'w')


def single_year(spec, carry):
    """두 기간 spec 에서 2기만 남기고 1기 이월 JSON 을 붙인다."""
    x = copy.deepcopy(spec)
    st = x['설정']
    st['기준일1'] = st.pop('기준일2')
    x['잔액'] = [r[:4] + [r[5] if len(r) > 5 else None] for r in x['잔액']]
    for sh in PERIOD_SHEETS:
        if not x.get(sh):
            continue
        col = 1 if sh in ('CF', '환율') else 0
        rows = []
        for r in x[sh]:
            if int(r[col]) == 2:
                r = list(r)
                r[col] = 1
                rows.append(r)
        x[sh] = rows
    x['연결이월'] = [carry]
    return x


def bs(R, k, disc):
    return sum(x['amt'] for x in R['periods'][k]['fs']['bs'] if x['disc'] == disc)


def main():
    C = Check('최초 연결 개시 재구성(설립형, 첫 기간 전 지분변동, 자본 환율 이력, 개시 확인 표, 이월 연속)')
    with tmpdir() as T:
        # 1. 사례 6건: verify exit 0, 기대값 일치, 개시 확인 표
        for cid in ('C-ACQ-140', 'C-ACQ-141', 'C-ACQ-142', 'C-FX-40', 'C-FX-41', 'C-GAAP-40'):
            spec, exp = spec_of(cid)
            R, rows, code, _ = run(T, spec, cid)
            C.true(f'{cid} verify exit 0', code == 0, '; '.join(fails(rows))[:300])
            oc = R['periods'][0].get('open_chk') or []
            C.true(f'{cid} 개시 확인 표 있음', bool(oc))
            C.true(f'{cid} 2기에는 개시 확인 표 없음', all(not P.get('open_chk') for P in R['periods'][1:]))
            txt = ' '.join(str(v) for x in oc for v in (x['item'], x['value'], x['basis'], x['ask']))
            bad = [b for b in BAN if b in txt]
            C.true(f'{cid} 개시 확인 문구 금지 표현 없음', not bad, str(bad))
            C.true(f'{cid} 개시 확인 열 5칸 값 채움', all(x['co'] and x['item'] and x['basis'] and x['ask'] for x in oc))
            o = O.expect(spec)
            C.true(f'{cid} 오라클 = expected.json', o == exp['keys'])
            import expected_keys
            for key, ev in exp['keys'].items():
                C.eq(f'{cid} {key}', expected_keys.get(R, key), ev, tol=2)
            items = {x['item']: x for x in oc}
            if cid in ('C-ACQ-140', 'C-ACQ-141', 'C-FX-40', 'C-FX-41'):
                C.true(f'{cid} 설립 출자 표시', items.get('취득 형태', {}).get('value') == '설립 출자')
                C.true(f'{cid} 설립형 영업권 없음', not any(x['disc'] == '영업권' and x['amt'] for x in R['periods'][0]['fs']['bs']))
                C.true(f'{cid} 설립형 공정가치 차액 항목 없음', '취득일 공정가치 차액' not in items)
            if cid == 'C-FX-40':
                C.eq('C-FX-40 이력 취득일 환율 반영', items['취득일 환율']['value'], 1100)
                C.eq('C-FX-40 이력 기초 환율', items['기초 환율(전기말)']['value'], 1450)
                C.eq('C-FX-40 이익잉여금 이력 환산 = 115,000 + 192,000 + 156,000 + 175,500', items['이익잉여금 역사적 환산']['value'], 638500)
                C.eq('C-FX-40 개시 환산차이(100%) = 1,500 x 1,450 - 1,100,000 - 638,500', items['개시 해외사업환산손익(100% 기준)']['value'], 436500)
                C.true('C-FX-40 취득일 환율 가정 행 제거', not any(a[0] == '환율' and a[1] == 'S' for a in R['assumptions']))
            if cid == 'C-FX-41':
                C.eq('C-FX-41 근사 기초 환율 = 첫 기간 평균', items['기초 환율(전기말)']['value'], 1400)
                C.true('C-FX-41 근사는 질문', '알려 주시겠어요' in items['이익잉여금 역사적 환산']['ask'])
            if cid == 'C-GAAP-40':
                C.eq('C-GAAP-40 기초까지 영업권 상각 = 100,000 x 54 / 96', items['영업권 누적 상각(기초까지)']['value'], 56250)
            if cid == 'C-ACQ-142':
                C.eq('C-ACQ-142 공정가치 차액 0(회계사 판단)', items['취득일 공정가치 차액']['value'], 0)
                C.true('C-ACQ-142 판단 입력 반영', items['취득일 공정가치 차액']['ask'] == '입력값 반영')
            if cid == 'C-ACQ-141':
                P0 = R['periods'][0]
                C.eq('C-ACQ-141 자본거래 차액 기초 누계', P0['eqtx']['open']['지분거래차액'], 10492)
                C.true('C-ACQ-141 첫 기간 전 지분변동 일할 질문', '손익 비율' in items['취득 이후 첫 기간 전 지분 변동']['ask'])
                C.true('C-ACQ-141 설립 후 증자 재구성 결함 없음', not R['errors'], str(R['errors'])[:200])

        # 2. 이월 연속: 두 기간 실행 1기 이월 JSON 으로 2기 단독 = 두 기간 실행 2기
        for cid in ('C-ACQ-141', 'C-FX-40'):
            spec, _ = spec_of(cid)
            R2, _, _, w2 = run(T, spec, cid + '_2y')
            carry = json.load(open(os.path.join(w2, f"연결이월_{spec['설정']['기준일1']}.json"), encoding='utf-8'))
            R1, rows1, code1, _ = run(T, single_year(spec, carry), cid + '_y2')
            C.true(f'{cid} 단독 2기 verify exit 0', code1 == 0, '; '.join(fails(rows1))[:300])
            a, b = R2['periods'][1], R1['periods'][0]
            dif = [k for k in set(a['cons']) | set(b['cons']) if round(a['cons'].get(k, 0) - b['cons'].get(k, 0))]
            C.true(f'{cid} 단독 2기 시산 = 두 기간 2기', not dif, str(dif)[:200])
            C.eq(f'{cid} 단독 2기 연결순이익', b['fs']['ni'], a['fs']['ni'])
            C.eq(f'{cid} 단독 2기 비지배지분', b['fs']['nci']['close'], a['fs']['nci']['close'])
            C.eq(f'{cid} 단독 2기 비지배 기초', b['fs']['nci']['open'], a['fs']['nci']['open'])
            C.true(f'{cid} 단독 2기 개시 확인 표 없음(이월 사용)', not b.get('open_chk'))
            if cid == 'C-ACQ-141':
                C.eq('C-ACQ-141 단독 2기 자본거래 차액 기초', b['eqtx']['open']['지분거래차액'], a['eqtx']['open']['지분거래차액'])

        # 3. 설립형 출자금 차이와 차액 행: 정중한 검토 항목
        spec, _ = spec_of('C-ACQ-140')
        x = copy.deepcopy(spec)
        x['회사'][1][8] = 345000
        for r in x['잔액']:
            if r[0] == 'P' and r[1] == '종속기업투자':
                r[4] = 345000
            if r[0] == 'P' and r[1] == '현금':
                r[4] = 255000
        R, rows, code, _ = run(T, x, 'found_diff')
        msg = [r for r in rows if '설립 출자인데' in r['name']]
        C.true('설립형 출자금 차이 검토 항목', bool(msg) and msg[0]['result'] == 'REVIEW')
        oc = {i['item']: i for i in R['periods'][0]['open_chk']}
        C.true('설립형 차이는 개시 확인에서 원인 질문', '차이 원인' in oc['취득 형태']['ask'])

        # 4. 첫 기간 전 추가취득(손익 비율 입력) 재구성: 지분율 70%에서 90%, 비지배지분 = 10% x 순자산
        spec, _ = spec_of('C-ACQ-142')
        x = copy.deepcopy(spec)
        x['회사'][1][5] = 0.75
        x['지분변동'] = [['S', '2022-01-01', '추가취득', 0.75, 0.9, 180000, 'Y', None, None, 0.4]]
        for r in x['잔액']:
            if r[0] == 'P' and r[1] == '종속기업투자':
                r[4] = 1080000
            if r[0] == 'P' and r[1] == '현금':
                r[4] = 220000
        R, rows, code, _ = run(T, x, 'early_buy')
        C.true('첫 기간 전 추가취득 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        C.eq('첫 기간 전 추가취득 비지배지분 = 10% x 1,390,000', bs(R, 0, '비지배지분'), 139000, tol=2)
        # 손계산: NA0 900,000, 기초 순자산 1,300,000, W 0.4 -> NA_e = 1,060,000. dN = 0.1 x 1,060,000 - 0.25 x 1,060,000 = -159,000
        # 차액(대변 +) = 0 - 180,000 + 159,000 = -21,000
        C.eq('첫 기간 전 추가취득 자본거래 차액 = -21,000', R['periods'][0]['eqtx']['open']['지분거래차액'], -21000)
        C.eq('첫 기간 전 추가취득 영업권 유지', bs(R, 0, '영업권'), 225000)
        oc = {i['item']: i for i in R['periods'][0]['open_chk']}
        C.true('손익 비율 입력이면 입력값 반영', oc['취득 이후 첫 기간 전 지분 변동']['ask'] == '입력값 반영')

        # 5. 해외 종속기업 첫 기간 전 지분변동: 재구성 범위 밖 결함(정중한 질문으로 개시 확인 표)
        spec, _ = spec_of('C-FX-41')
        x = copy.deepcopy(spec)
        x['지분변동'] = [['S', '2023-06-30', '추가취득', 0.6, 0.7, 300000, 'Y']]
        R, rows, code, _ = run(T, x, 'fx_early')
        C.true('해외 첫 기간 전 지분변동은 결함', any('범위 밖' in e for e in R['errors']))
        oc = {i['item']: i for i in R['periods'][0].get('open_chk') or []}
        C.true('해외 첫 기간 전 지분변동 개시 확인 질문', '알려 주시겠어요' in (oc.get('취득 이후 첫 기간 전 지분 변동') or {}).get('ask', ''))

        # 6. 첫 기간 안 취득(재구성 아님)은 개시 확인 표 없음
        spec, _ = spec_of('C-ACQ-140')
        x = copy.deepcopy(spec)
        x['회사'][1][7] = '2025-01-01'
        for r in x['잔액']:
            if r[0] == 'S' and r[1] == '이익잉여금':
                r[4] = 0
            if r[0] == 'S' and r[1] == '현금':
                r[4] = 597000
        R, rows, code, _ = run(T, x, 'in_period')
        C.true('첫 기간 안 취득 개시 확인 표 없음', not R['periods'][0].get('open_chk'))
        C.true('첫 기간 안 설립 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
