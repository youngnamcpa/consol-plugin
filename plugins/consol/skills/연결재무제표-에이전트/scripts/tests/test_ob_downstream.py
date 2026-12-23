# -*- coding: utf-8 -*-
"""외부차이(종속기업투자 일시적차이) 장부금액의 하향 미실현 차감 정책 outside_basis_downstream (KC-DTX-013).

K-IFRS 제1012호 문단 38 은 "영업권의 장부금액을 포함하여 순자산 중 지배기업 지분" 만 정하고 하향 미실현 처리는 정하지 않는다.
기본 none(차감 안 함, 종전 동작). pretax 는 기말 하향 미실현 잔액, after_tax 는 매입회사 세율 세효과 차감 후 잔액을 뺀다.

자료(K-IFRS, 2개 기준일, 마감전). P 가 S(70%, 세율 20%)를 취득원가 140,000(세무기준액 같음)에 연초 취득, 외부차이 세율 22%.
  1년차 하향 재고 미실현 4,500(P->S), 상향 2,500. 2년차 하향 6,000, 상향 2,000.
  기대값은 case_oracle_obd(엔진 import 없음)로 낸다. 정책별 외부차이 1년차 손계산:
    none 4,628(대변), pretax 4,628 - 4,500 x 22% = 3,638, after_tax 4,628 - (4,500 - 900) x 22% = 3,836
검사: 정책별 외부차이·순이익·법인세비용 = 오라클, verify exit 0, 공란이면 엔진 안내 항목(INFO), 선택값이면 정책 REVIEW,
      허용 밖 값은 입력 결함, 정책 필드와 허용값, 하향 미실현이 없으면 정책과 무관하게 결과 같음
"""
import copy
import os
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.dirname(HERE))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import run_spec, key  # noqa: E402
import case_oracle_obd as O  # noqa: E402
import consol_policy as CP  # noqa: E402


def co(code, kind, tax, share=1, acct=None, acq=None, cost=None, ob='N', ob_base=None, ob_rate=None):
    return [code, code, kind, 'KRW', tax, share, acct, acq, cost, None, None, None, None, None, ob, ob_base, ob_rate, '', None, None, None]


BASE = {
    '설정': {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금',
           '기준일1': '2024-12-31', '기준일2': '2025-12-31'},
    '회사': [co('P', '지배', 0.22), co('S', '종속', 0.2, 0.7, '주식S', '2024-01-01', 140000, 'Y', None, 0.22)],
    '취득시 자본': [['S', '자본금', 150000, ''], ['S', '이익잉여금', 30000, '']],
    '잔액': [
        ['P', '주식S', '종속기업투자', '자산', 140000, 140000], ['P', '재고자산', '재고자산', '자산', 30000, 35000],
        ['P', '현금', '현금및현금성자산', '자산', 226800, 280300], ['P', '자본금', '자본금', '자본-기타', 300000, 300000],
        ['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 50000, 96800], ['P', '매출', '매출액', '수익', 200000, 260000],
        ['P', '매출원가', '매출원가', '비용', 140000, 185000], ['P', '법인세비용', '법인세비용', '비용', 13200, 16500],
        ['S', '재고자산', '재고자산', '자산', 22000, 28000], ['S', '현금', '현금및현금성자산', '자산', 190000, 220000],
        ['S', '자본금', '자본금', '자본-기타', 150000, 150000], ['S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 30000, 62000],
        ['S', '매출', '매출액', '수익', 120000, 150000], ['S', '매출원가', '매출원가', '비용', 80000, 105000],
        ['S', '법인세비용', '법인세비용', '비용', 8000, 9000]],
    '미실현_재고': [[1, 'P', 'S', 15000, 0.3, '재고자산', '매출원가', None, '하향'], [1, 'S', 'P', 10000, 0.25, '재고자산', '매출원가', None, '상향'],
                [2, 'P', 'S', 20000, 0.3, '재고자산', '매출원가', None, '하향'], [2, 'S', 'P', 8000, 0.25, '재고자산', '매출원가', None, '상향']],
}
KEYS = [f'{k}@{i}' for i in (1, 2) for k in ('DT.외부차이.기말', 'DT.미실현재고.기말', 'PL.연결순이익', 'PL.지배귀속', 'PL.비지배귀속', 'PL.법인세비용')]


def spec(pol=None, downstream=True):
    sp = copy.deepcopy(BASE)
    if pol:
        sp['정책'] = [['outside_basis_downstream', pol]]
    if not downstream:
        sp['미실현_재고'] = [r for r in sp['미실현_재고'] if r[1] != 'P']
    return sp


def review(rows, word):
    return [r for r in rows if r['result'] == 'REVIEW' and word in str(r['name'])]


def main():
    ck = Check('외부차이 하향 미실현 차감 정책')
    f = CP.FIELDS['outside_basis_downstream']
    ck.true('정책 필드 기본 none(두 기준)', f['defaults'] == {CP.STD_IFRS: 'none', CP.STD_GAAP: 'none'})
    ck.true('허용값 none, pretax, after_tax', f['allowed'][CP.STD_IFRS] == ['none', 'pretax', 'after_tax'])
    ck.eq('오라클 1년차 none 4,628', O.expect(spec(), ['DT.외부차이.기말@1'])['DT.외부차이.기말@1'], -4628)
    ck.eq('오라클 1년차 pretax 3,638', O.expect(spec('pretax'), ['DT.외부차이.기말@1'])['DT.외부차이.기말@1'], -3638)
    ck.eq('오라클 1년차 after_tax 3,836', O.expect(spec('after_tax'), ['DT.외부차이.기말@1'])['DT.외부차이.기말@1'], -3836)
    with tmpdir() as td:
        res = {}
        for pol in (None, 'none', 'pretax', 'after_tax'):
            lab = pol or '공란'
            R, rows, code = run_spec(spec(pol), os.path.join(td, lab))
            ck.true(f'{lab} verify exit 0', code == 0, str(fails(rows or [])[:3]) if rows else str(code))
            exp = O.expect(spec(pol), KEYS)
            for k in KEYS:
                ck.eq(f'{lab} {k}', key(R, k), exp[k])
            res[lab] = (R, rows or [])
        ck.true('공란이면 엔진 안내 항목(INFO, 차감하지 않음)', any(r['result'] == 'INFO' and '하향 미실현 6,000' in str(r['name']) for r in res['공란'][1]), '')
        ck.true('공란이면 검토 항목은 없음', not review(res['공란'][1], '하향 미실현 6,000'), '')
        ck.true('none 입력이면 검토 항목 없음', not review(res['none'][1], '하향 미실현') and not review(res['none'][1], 'outside_basis_downstream'))
        ck.true('pretax 선택이면 정책 REVIEW', bool(review(res['pretax'][1], 'outside_basis_downstream')))
        ck.eq('공란 = none 결과 같음(외부차이 2년차)', key(res['공란'][0], 'DT.외부차이.기말@2'), key(res['none'][0], 'DT.외부차이.기말@2'))
        R, rows, code = run_spec(spec('gross'), os.path.join(td, 'bad'))
        ck.true('허용 밖 값은 입력 결함(실행 안 됨)', R is None or code != 0, str(code))
        a = run_spec(spec('pretax', downstream=False), os.path.join(td, 'nd_pre'))
        b = run_spec(spec(None, downstream=False), os.path.join(td, 'nd_blank'))
        ck.eq('하향 미실현 없으면 정책 무관', key(a[0], 'DT.외부차이.기말@2'), key(b[0], 'DT.외부차이.기말@2'))
        ck.true('하향 미실현 없으면 공란 검토 항목 없음', not review(b[1], '하향 미실현'))
    return ck.done()


if __name__ == '__main__':
    sys.exit(main())
