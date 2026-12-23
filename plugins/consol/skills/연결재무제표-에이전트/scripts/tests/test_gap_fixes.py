# -*- coding: utf-8 -*-
"""검증을 통과하면서 금액이 틀리던 결함 5건의 보완 회귀(사례 C-NCI-58·59·60, C-ACQ-130, C-CHG-79 와 입력 변형).

  1 수기조정 비지배 배분(06 수기조정 10번째 칸 Y): 종속기업 블록 손익을 조정 순이익에 넣어 비지배 배분(K-IFRS 제1110호 문단 B94).
    공란이면 종전(전액 지배) + REVIEW, 지배기업 블록 Y 는 V01
  2 지분율이 바뀌는 증자 신주발행비(지분변동 34번째 칸): 지배 납입분 = 발행비 x 납입 / 발행 총액 을 연결 비용(KC-NCI-019). 공란이면 REVIEW
  3 단계취득 별도 장부 대체손익(지분변동 35·36번째 칸): 연결상 장부금액 = 별도 장부금액 - 대체손익, 별도 손익 제거. 공란이고 누적원가로 보이면 REVIEW
  4 종속기업 기초 이익잉여금 차이(회사 시트 22번째 칸 당기손익): 당기손익 경로와 비지배 순이익 귀속. 공란이면 자본 + REVIEW
  5 지배력 상실 연도 잔여지분(관계기업) 지분법: 관계기업 시트 같은 기준일 행. 없으면 REVIEW, 순이익 공란이면 V01
기대값은 사례 expected.json(scripts/case_oracle_gap.py 독립 손계산).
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


def run(spec, td, name):
    inp = consol_cases.materialize(spec, os.path.join(td, name, 'input'))
    return run_engine(inp, os.path.join(td, name, 'work'))


def key(R, k):
    try:
        return expected_keys.get(R, k)
    except Exception:  # noqa
        return None


def reviews(R, word):
    return [c for P in R['periods'] for c in P.get('checks', []) if c[-1] == 'REVIEW' and word in str(c[0])]


def main():
    ck = Check('엔진 결함 보완(수기조정 비지배, 증자 발행비, 단계취득 대체손익, 기초 차이, 상실 연도 잔여지분)')
    with tmpdir() as td:
        for cid in ('C-NCI-58', 'C-NCI-59', 'C-NCI-60', 'C-ACQ-130', 'C-CHG-79'):
            _, spec, exp = consol_cases.load_case(cid)
            R, rows, code = run(spec, td, cid)
            ck.true(f'{cid} verify exit 0', code == 0, '; '.join(fails(rows))[:300])
            for k, v in exp['keys'].items():
                ck.eq(f'{cid} {k}', key(R, k), v, 1)

        # 1 공란이면 종전(전액 지배) + REVIEW, 지배기업 블록 Y 는 V01
        _, spec, _ = consol_cases.load_case('C-NCI-58')
        s1 = copy.deepcopy(spec)
        for r in s1['수기조정']:
            r[9] = None
        R, rows, code = run(s1, td, 'man_blank')
        ck.eq('수기조정 공란 지배귀속(종전 전액 지배)', key(R, 'PL.지배귀속@2'), 93000)
        ck.true('수기조정 공란 REVIEW', bool(reviews(R, '비지배 배분 칸 공란')))
        s2 = copy.deepcopy(spec)
        for r in s2['수기조정']:
            r[1] = 'P'
        R, rows, code = run(s2, td, 'man_parent')
        ck.true('지배기업 블록 Y 는 V01', any('비지배 배분 Y 는' in e for e in R['errors']), str(R['errors'])[:200])

        # 2 지분율 변동 증자 발행비 칸 공란: REVIEW, 종전 금액
        _, spec, _ = consol_cases.load_case('C-NCI-60')
        s = copy.deepcopy(spec)
        s['지분변동'][0][33] = None
        R, rows, code = run(s, td, 'icost_blank')
        ck.eq('발행비 공란 연결순이익(종전)', key(R, 'PL.연결순이익@2'), 50000)
        ck.true('발행비 공란 REVIEW', bool(reviews(R, '신주발행비 총액 칸 공란')))

        # 3 단계취득 대체손익 칸 공란: 누적원가 패턴 REVIEW, 종전 금액
        _, spec, _ = consol_cases.load_case('C-ACQ-130')
        s = copy.deepcopy(spec)
        s['지분변동'][0][34] = None
        s['지분변동'][0][35] = None
        R, rows, code = run(s, td, 'sep_blank')
        ck.eq('대체손익 공란 연결순이익(종전)', key(R, 'PL.연결순이익@1'), 59000)
        ck.true('대체손익 공란 REVIEW', bool(reviews(R, '누적원가로 바꾸며')))
        s['지분변동'][0][34] = -6000
        R, rows, code = run(s, td, 'sep_noacct')
        ck.true('대체손익 계정 공란 V01', any('대체손익 금액이 있으면 계정 필수' in e for e in R['errors']), str(R['errors'])[:200])

        # 4 기초 이익잉여금 차이 칸 공란: 자본(종전) + REVIEW
        _, spec, _ = consol_cases.load_case('C-NCI-59')
        s = copy.deepcopy(spec)
        s['회사'][1][21] = None
        R, rows, code = run(s, td, 'odiff_blank')
        ck.true('기초 차이 공란 exit 0', code == 0, '; '.join(fails(rows))[:300])
        ck.eq('기초 차이 공란 연결순이익(종전)', key(R, 'PL.연결순이익@3'), 90000)
        ck.eq('기초 차이 공란 이익잉여금(자본 경로, 같은 금액)', key(R, 'BS.이익잉여금@3'), 267600)
        ck.true('기초 차이 공란 REVIEW', bool(reviews(R, '전기 연결 이월값과 다름')))
        s['회사'][1][21] = '기타'
        R, rows, code = run(s, td, 'odiff_bad')
        ck.true('기초 차이 처리 허용값 밖 V01', any('기초 이익잉여금 차이 처리 칸' in e for e in R['errors']), str(R['errors'])[:200])

        # 5 상실 연도 관계기업 시트 행 없음: REVIEW, 순이익 공란: V01
        _, spec, _ = consol_cases.load_case('C-CHG-79')
        s = copy.deepcopy(spec)
        s['관계기업'] = [x for x in s['관계기업'] if x[1] != 2]
        R, rows, code = run(s, td, 'ret_norow')
        ck.eq('상실 연도 행 없음 관계기업투자(시작 금액)', key(R, 'BS.관계기업투자@2'), 54000)
        ck.true('상실 연도 행 없음 REVIEW', bool(reviews(R, '지분법 미반영')))
        s = copy.deepcopy(spec)
        s['관계기업'][0][3] = None
        R, rows, code = run(s, td, 'ret_noni')
        ck.true('상실 연도 순이익 공란 V01', any('순이익(상실일 이후분) 필수' in e for e in R['errors']), str(R['errors'])[:200])
    return ck.done()


if __name__ == '__main__':
    sys.exit(main())
