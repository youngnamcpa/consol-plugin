# -*- coding: utf-8 -*-
"""자본 내부 대체, 지배기업 별도 투자주식 손상 되돌림, 현금흐름표 미제출 회사, 수기조정 Y 누계 종속기업 처분 회귀
(사례 C-NCI-61·62·63, C-ACQ-131, C-CHG-80·81, C-CF-40 과 입력 변형).

  1 자본 내부 대체(주식배당·무상증자·결손보전·무상감자): 자본-기타 변동을 계정별로 되돌리고 이익잉여금과 주고받은 금액도 제거, 비지배 배분 없음.
    이익잉여금 직접 변동과 맞지 않으면(주식보상 등이 섞임) 종전 처리 + REVIEW. 이월 자료 없는 재구성은 지분변동 시트 무상 자본변동 행이 있을 때만
  2 지배기업 별도 투자주식 손상(회사 시트 24·25번째 칸): 손상·환입을 연결에서 되돌림, 다음 연도 개시 이월, 처분, 재구성 기초 누계.
    칸 공란이고 장부 투자주식 < 취득대가이면 REVIEW. 손익 계정이 아니면 V01, 환입 누계 초과 V01
  3 현금흐름표 미제출 회사: 기초현금 = 전기말 재무상태표 현금, 당기순이익 줄 + 기타(자료 미제출), REVIEW 와 재요청
  4 수기조정 Y 누계 종속기업 처분(이월 JSON 경로 포함), 처분 연도 기초 차이 당기손익 칸 REVIEW
기대값은 사례 expected.json(scripts/case_oracle_cap.py 독립 손계산).
"""
import copy
import json
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, run_engine, fails, Check  # noqa: E402
import consol_cases  # noqa: E402
import expected_keys  # noqa: E402

CASES = ('C-NCI-61', 'C-NCI-62', 'C-NCI-63', 'C-ACQ-131', 'C-CHG-80', 'C-CF-40', 'C-CHG-81')


def run(spec, td, name):
    inp = consol_cases.materialize(spec, os.path.join(td, name, 'input'))
    return run_engine(inp, os.path.join(td, name, 'work'))


def key(R, k):
    try:
        return expected_keys.get(R, k)
    except Exception:  # noqa
        return None


def checks(R, word, level='REVIEW'):
    return [c for P in R['periods'] for c in P.get('checks', []) if c[-1] == level and word in str(c[0])]


def v05(rows):
    return [r for r in rows if r['code'] == 'V05' and r['result'] == 'FAIL']


def only_dates(spec, keep):
    """기준일 일부만 남긴 입력(이월 자료 없음 = 재구성 경로). keep: 남길 기준일 번호(1부터) 목록."""
    s = copy.deepcopy(spec)
    st = s['설정']
    ds = [st[f'기준일{i}'] for i in keep]
    for k in [k for k in st if k.startswith('기준일')]:
        del st[k]
    for i, d in enumerate(ds, 1):
        st[f'기준일{i}'] = d
    s['잔액'] = [r[:4] + [r[3 + i] for i in keep] for r in s['잔액']]
    s.pop('개시자본', None)
    return s


def main():
    ck = Check('자본 내부 대체, 별도 투자주식 손상 되돌림, CF 미제출 회사, 수기조정 Y 누계 처분')
    with tmpdir() as td:
        for cid in CASES:
            _, spec, exp = consol_cases.load_case(cid)
            R, rows, code = run(spec, td, cid)
            ck.true(f'{cid} verify exit 0', code == 0, '; '.join(fails(rows))[:300])
            for k, v in exp['keys'].items():
                ck.eq(f'{cid} {k}', key(R, k), v, 1)

        # 1-1 결손보전에 다른 자본-기타 감소(이익잉여금 밖)가 섞이면 자동 처리하지 않고 종전(V05) + REVIEW
        _, spec, _ = consol_cases.load_case('C-NCI-61')
        s = copy.deepcopy(spec)
        for r in s['잔액']:
            if r[0] == 'S' and r[1] == '자본잉여금':
                r[5], r[6] = 5000, 5000
            if r[0] == 'S' and r[1] == '기타자산':
                r[5], r[6] = 112000, 121000
        R, rows, code = run(s, td, 'recl_mixed')
        ck.true('섞인 자본 변동 REVIEW(자동 처리 안 함)', bool(checks(R, '아직 자동 처리하지 않습니다')))
        ck.true('섞인 자본 변동 V05 FAIL(종전, 틀린 숫자로 통과하지 않음)', bool(v05(rows)))

        # 1-2 재구성(이월 없음): 기초 전 결손보전. 무상 자본변동 행이 있으면 대체로 처리, 없으면 종전 + REVIEW
        s = only_dates(spec, [3])
        R, rows, code = run(s, td, 'recl_recon_norow')
        ck.true('재구성 행 없음 REVIEW', bool(checks(R, '무상 자본변동 행도 없음')))
        ck.true('재구성 행 없음 V05 FAIL(종전)', bool(v05(rows)))
        s['지분변동'] = [['S', '2024-06-30', '결손보전', 0.65, 0.65, 0, 'Y', None, None, None, None, None, '']]
        R, rows, code = run(s, td, 'recl_recon_row')
        ck.true('재구성 행 있음 V05 통과', not v05(rows), '; '.join(fails(rows))[:300])
        ck.eq('재구성 행 있음 비지배지분', key(R, 'BS.비지배지분@1'), 42700, 1)
        ck.eq('재구성 행 있음 자본잉여금(지배기업 금액)', key(R, 'BS.자본잉여금@1'), 20000, 1)
        ck.true('재구성 INFO', bool(checks(R, '자본 내부 대체', 'INFO')))

        # 1-3 지분변동 시트 결손보전 유형 허용, 지분율 변동은 V01
        _, spec, _ = consol_cases.load_case('C-NCI-63')
        s = copy.deepcopy(spec)
        s['지분변동'][1][4] = 0.7
        R, rows, code = run(s, td, 'recl_noop_share')
        ck.true('무상 자본변동 지분율 변동 V01', any('지분율이 바뀌지 않음' in e for e in R['errors']), str(R['errors'])[:200])

        # 2-1 손상 칸 공란: 종전(V05 FAIL) + REVIEW 안내
        _, spec, _ = consol_cases.load_case('C-ACQ-131')
        s = copy.deepcopy(spec)
        s['회사'][1][23] = None
        R, rows, code = run(s, td, 'imp_blank')
        ck.true('손상 칸 공란 REVIEW', bool(checks(R, '24번째 칸')))
        ck.true('손상 칸 공란 V05 FAIL(종전)', bool(v05(rows)))
        # 2-2 손익 계정이 아니면 V01
        s['회사'][1][23] = '기타자산'
        R, rows, code = run(s, td, 'imp_notpl')
        ck.true('손상 계정 손익 아님 V01', any('지배기업 손익 계정이 아닙니다' in e for e in R['errors']), str(R['errors'])[:200])
        # 2-3 환입 누계 초과 V01
        s = copy.deepcopy(spec)
        for r in s['잔액']:
            if r[0] == 'P' and r[1] == '종속기업투자손상차손':
                r[6] = -25000
            if r[0] == 'P' and r[1] == '주식S':
                r[6] = 71000
            if r[0] == 'P' and r[1] == '기타자산':
                r[6] = 318000 - 19000 + 19000
            if r[0] == 'P' and r[1] == '수익':
                r[6] = 140000 - 19000
        R, rows, code = run(s, td, 'imp_over')
        ck.true('환입 누계 초과 V01', any('환입 누계가 손상차손 누계를 넘습니다' in e for e in R['errors']), str(R['errors'])[:200])
        # 2-4 재구성(이월 없음): 기초 누계 = 취득대가 - 기준일 장부 - 당기 금액
        s = only_dates(spec, [3])
        R, rows, code = run(s, td, 'imp_recon')
        ck.true('손상 재구성 V05 통과', not v05(rows), '; '.join(fails(rows))[:300])
        ck.eq('손상 재구성 연결순이익', key(R, 'PL.연결순이익@1'), 43000, 1)
        ck.eq('손상 재구성 자본총계', key(R, 'BS.자본총계@1'), 404000, 1)
        ck.eq('손상 재구성 개시 되돌림 투자주식', key(R, 'ENTRY.별도손상환원:개시.주식S@1'), 18000, 0.5)
        ck.true('손상 재구성 가정 행', any(a[0] == '별도 손상' for a in R['assumptions']))

        # 3 CF 미제출: REVIEW 와 재요청, 당기순이익 줄
        _, spec, _ = consol_cases.load_case('C-CF-40')
        R, rows, code = run(spec, td, 'cf_note')
        notes = [n for P in R['periods'] for n in (P['cf'].get('notes') or [])]
        ck.true('CF 미제출 REVIEW', any(n[0] == 'REVIEW' and '현금흐름표 미제출' in n[1] for n in notes), str(notes)[:200])
        ck.true('CF 미제출 재요청', any('S 기준일2 현금흐름표' in r[0] for r in R['requests']), str(R['requests'])[:200])

        # 4 수기조정 Y 누계 처분: 이월 JSON 으로 처분 연도만 실행해도 같은 금액, 당기손익 칸이면 REVIEW
        _, spec, exp = consol_cases.load_case('C-CHG-81')
        R, rows, code = run(spec, td, 'chg81_full')
        cj = json.load(open(os.path.join(td, 'chg81_full', 'work', '연결이월_2025-12-31.json'), encoding='utf-8'))
        s = only_dates(spec, [4])
        s['수기조정'] = []
        s['연결이월'] = [cj]
        R, rows, code = run(s, td, 'chg81_next')
        ck.true('처분 연도 이월 실행 exit 0', code == 0, '; '.join(fails(rows))[:300])
        for k in ('PL.연결순이익', 'BS.이익잉여금', 'BS.자본총계'):
            ck.eq(f'처분 연도 이월 실행 {k}', key(R, k + '@1'), exp['keys'][k + '@4'], 1)
        ck.true('처분 연도 기초 차이 칸 REVIEW', bool(checks(R, '처분손익은 전기 연결 이월 순자산')))
    return ck.done()


if __name__ == '__main__':
    sys.exit(main())
