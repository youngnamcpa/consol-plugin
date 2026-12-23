# -*- coding: utf-8 -*-
"""지배구조·관계기업 누락 기능 보완 회귀(사례 C-EQM-76, C-STR-40, C-STR-41 과 입력 변형).

  1 관계기업 비상각 공정가치 차액의 외부 처분 실현(03_PPA PPA실현 시트 관계기업 행, K-IFRS 제1028호 문단 32). 행이 없으면 종전(미실현 유지)
  2 종속기업이 FVOCI 로 보유한 지배기업 주식 처분: 자기주식 처분 자본거래(K-IFRS 제1032호 문단 33). 보유회사가 기타포괄손익 누계를
    이익잉여금으로 옮긴 금액(소유관계 16번째 칸, 제1109호 문단 B5.7.1)은 되돌리고 비지배 배분에서 뺀다. 공란이면 대체 없음 + REVIEW
  3 지분 0% 종속기업(계약·의결권 위임): 순자산 전부 비지배지분(제1103호 문단 44). 지분율 50% 이하 종속기업은 회사 시트 지배력 판단
    근거 칸이 비면 REVIEW, 있으면 INFO
  4 비순차 취득 보유분 연결 기준 원가: 공란이면 REVIEW 로 두 방식 기준값 안내, 입력값이면 INFO(정책 칸은 두지 않음)
기대값은 사례 expected.json(scripts/case_oracle_eqm.py, case_oracle_str.py 독립 손계산).
"""
import copy
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, run_engine, fails, Check  # noqa: E402
import consol_cases  # noqa: E402
import expected_keys  # noqa: E402
import case_oracle_str  # noqa: E402


def run(spec, td, name):
    inp = consol_cases.materialize(spec, os.path.join(td, name, 'input'))
    return run_engine(inp, os.path.join(td, name, 'work'))


def key(R, k):
    try:
        return expected_keys.get(R, k)
    except Exception:  # noqa
        return None


def checks(R, word, lvl='REVIEW'):
    return [c for P in (R or {}).get('periods', []) for c in P.get('checks', []) if c[-1] == lvl and word in str(c[0])]


def main():
    ck = Check('지배구조·관계기업 누락 기능 보완(관계기업 토지 처분 실현, FVOCI 지배기업 주식 처분, 지분 0% 종속기업, 비순차 취득 안내)')
    with tmpdir() as td:
        for cid in ('C-EQM-76', 'C-STR-40', 'C-STR-41'):
            _, spec, exp = consol_cases.load_case(cid)
            R, rows, code = run(spec, td, cid)
            ck.true(f'{cid} verify exit 0', code == 0, '; '.join(fails(rows))[:300])
            for k, v in exp['keys'].items():
                ck.eq(f'{cid} {k}', key(R, k), v, 1)

        # 1 실현 행이 없으면 종전(공정가치 차액 유지): 2년차 지분법손익 = p x 순이익
        _, spec, _ = consol_cases.load_case('C-EQM-76')
        s = copy.deepcopy(spec)
        s.pop('PPA실현', None)
        R, rows, code = run(s, td, 'eqm_noreal')
        ck.true('실현 행 없음 verify exit 0', code == 0)
        ck.eq('실현 행 없음 2년차 지분법손익(종전)', key(R, 'PL.지분법손익@2'), -450, 1)
        ck.true('실현 행 없음 REVIEW(PPA실현 입력 안내)', bool(checks(R, 'PPA실현 시트에 관계기업 코드로')))
        s = copy.deepcopy(spec)
        s['PPA실현'] = [['A', '토지', '2025-04-30', 0.7, '', ''], ['A', '토지', '2026-09-30', 0.4, '', '']]
        R, rows, code = run(s, td, 'eqm_over')
        ck.true('실현 비율 누계 1 초과 V01', code != 0 and any('실현 비율 누계' in e for e in R['errors']))
        s = copy.deepcopy(spec)
        s['PPA'] = [['A', '건물', '토지', 7500, '상각', 60, '', '', None]]
        s['PPA실현'] = [['A', '건물', '2025-04-30', 1, '', '']]
        R, rows, code = run(s, td, 'eqm_amort')
        ck.true('상각 항목 실현 입력 V01', code != 0 and any('상각 항목' in e for e in R['errors']))

        # 2 대체액 공란: 보유회사가 대체하지 않은 장부(기타포괄손익 누계 유지)로 바꾸면 같은 결과 + REVIEW
        _, spec, exp = consol_cases.load_case('C-STR-40')
        s = copy.deepcopy(spec)
        s['소유관계'][1][15] = None
        for r in s['잔액']:
            if r[0] == 'S' and r[1] == '이익잉여금':
                r[5] = 5000
            if r[0] == 'S' and r[1] == '금융자산평가손익':
                r[5] = 4500
        R, rows, code = run(s, td, 'ts_keep')
        ck.true('대체 없음 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        for k in ('BS.비지배지분@2', 'BS.자본총계@2', 'PL.연결순이익@2'):
            ck.eq(f'대체 없음 {k}', key(R, k), exp['keys'][k], 1)
        ck.true('대체액 공란 REVIEW', bool(checks(R, '대체액 칸 공란')))
        # 대체했는데 칸을 비우면 비지배지분이 대체액 x 비지배율만큼 커진다(REVIEW 로 알림)
        s = copy.deepcopy(spec)
        s['소유관계'][1][15] = None
        R, rows, code = run(s, td, 'ts_blank')
        ck.true('대체했는데 공란: REVIEW', bool(checks(R, '대체액 칸 공란')))
        ck.true('대체했는데 공란: 비지배지분 차이 발생(입력 필요)', abs((key(R, 'BS.비지배지분@2') or 0) - exp['keys']['BS.비지배지분@2']) > 1)
        # 대체액 칸은 FVOCI 처분 행에만
        s = copy.deepcopy(spec)
        s['소유관계'][1][5] = 'FVPL'
        s['소유관계'][1][9] = '매출'
        R, rows, code = run(s, td, 'ts_fvpl_tr')
        ck.true('FVPL 행 대체액 V01', code != 0 and any('대체액 칸은 FVOCI' in e for e in R['errors']))
        # 오라클 자체 점검: 손계산 값
        ck.eq('오라클 비지배지분@2 = 0.3 x (55,000 + 5,000 + 2,500)', case_oracle_str.expect(spec, ['BS.비지배지분@2'])['BS.비지배지분@2'], 18750)

        # 3 지배력 판단 근거: 사례(근거 있음)는 INFO, 비우면 REVIEW. 50% 초과는 점검 없음
        _, spec, _ = consol_cases.load_case('C-STR-41')
        R, rows, code = run(spec, td, 'ctrl_basis')
        ck.true('근거 있음 REVIEW 없음', not checks(R, '지배력 판단 근거'))
        ck.true('근거 있음 INFO 2건', len(checks(R, '지배력 판단 근거', 'INFO')) == 2)
        s = copy.deepcopy(spec)
        for r in s['회사'][1:]:
            r[22] = ''
        R, rows, code = run(s, td, 'ctrl_blank')
        ck.true('근거 공란 verify exit 0(금액 불변)', code == 0)
        ck.eq('근거 공란 비지배지분 불변', key(R, 'BS.비지배지분@1'), 4940, 1)
        ck.true('근거 공란 REVIEW 2건(0%, 40%)', len(checks(R, '지배력 판단 근거 칸이 비어')) == 2)
        s2 = copy.deepcopy(s)
        s2['회사'][2][5] = 0.6
        R, rows, code = run(s2, td, 'ctrl_major')
        ck.true('60% 종속기업은 근거 점검 없음', len(checks(R, '지배력 판단 근거 칸이 비어')) == 1)
        s3 = copy.deepcopy(spec)
        s3['회사'][1][8] = 300
        R, rows, code = run(s3, td, 'zero_cost')
        ck.true('지분 0% 취득대가 입력 REVIEW', bool(checks(R, '지분 0% 종속기업에 취득대가')))
        s4 = copy.deepcopy(spec)
        s4['회사'][1][10] = '2024-09-30'
        s4['회사'][1][11] = 0
        R, rows, code = run(s4, td, 'zero_disp')
        ck.true('지분 0% 처분은 정중한 V01', code != 0 and any('아직 자동 처리하지 않습니다' in e for e in R['errors']))
        s5 = copy.deepcopy(spec)
        s5['회사'][1][5] = -0.1
        R, rows, code = run(s5, td, 'neg_share')
        ck.true('음수 지분율 V01', code != 0)
        # 소유관계 시트 지분 0% 행: 의결권 칸이 있으면 받는다, 없으면 V01
        s6 = copy.deepcopy(spec)
        s6['소유관계'] = [['P', 'S', 0, '2024-01-01', 0.55, '원가', '종속기업투자', 0]]
        R, rows, code = run(s6, td, 'own_zero')
        ck.true('소유관계 지분 0% + 의결권 0.55 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        ck.eq('소유관계 지분 0% 비지배지분', key(R, 'BS.비지배지분@1'), 4940, 1)
        s6['소유관계'][0][4] = None
        R, rows, code = run(s6, td, 'own_zero_novote')
        ck.true('소유관계 지분 0% 의결권 공란 V01', code != 0)

        # 4 비순차 취득: 연결 기준 원가 공란 REVIEW(기준값 a x N), 입력값 INFO
        a1, a2 = '2023-01-01', '2024-01-01'
        nonseq = {'설정': {'연결실체명': 'X', '지배기업 회사코드': 'P', '기준일1': '2024-12-31', '잔액 기준(마감전/마감후)': '마감후',
                         '이익잉여금 계정': '이익잉여금'},
                  '회사': [['P', 'P', '지배', 'KRW', 0, 1] + [None] * 15,
                         ['S', 'S', '종속', 'KRW', 0, 0.75, '주식S', a2, 9000] + [None] * 12,
                         ['T', 'T', '종속', 'KRW', 0, 0.9, '주식T', a2, 3000] + [None] * 12],
                  '취득시 자본': [['S', '자본금', 10000, ''], ['T', '자본금', 4000, '']],
                  '공시계정': [['기타자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['영업권', '비유동자산', 3, ''],
                           ['자본금', '자본금', 4, ''], ['이익잉여금', '이익잉여금', 5, '']],
                  '잔액': [['P', '주식S', '종속기업투자', '자산', 9000], ['P', '기타자산', '기타자산', '자산', 1000],
                         ['P', '자본금', '자본금', '자본-기타', 10000], ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0],
                         ['S', '주식T', '종속기업투자', '자산', 3000], ['S', '기타자산', '기타자산', '자산', 7000],
                         ['S', '자본금', '자본금', '자본-기타', 10000], ['S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0],
                         ['T', '기타자산', '기타자산', '자산', 4000], ['T', '자본금', '자본금', '자본-기타', 4000],
                         ['T', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0]],
                  '소유관계': [['P', 'S', 0.75, a2], ['S', 'T', 0.9, a1, None, None, '주식T', 3000, None]]}
        R, rows, code = run(nonseq, td, 'nonseq_blank')
        hit = checks(R, '비순차 취득')
        ck.true('비순차 취득 연결 기준 원가 공란 REVIEW', bool(hit))
        ck.true('REVIEW 기준값 a x N = 3,600', bool(hit) and '3,600' in hit[0][0])
        s = copy.deepcopy(nonseq)
        s['소유관계'][1][8] = 3600
        s['회사'][2][8] = 3600
        s['PPA'] = [['S', 'T 주식 공정가치', '주식T', 600, '비상각', None, None, None, 0]]
        R, rows, code = run(s, td, 'nonseq_given')
        ck.true('비순차 취득 입력값 verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        ck.true('비순차 취득 입력값 INFO', bool(checks(R, '비순차 취득', 'INFO')) and not checks(R, '비순차 취득'))
    return ck.done()


if __name__ == '__main__':
    sys.exit(main())
