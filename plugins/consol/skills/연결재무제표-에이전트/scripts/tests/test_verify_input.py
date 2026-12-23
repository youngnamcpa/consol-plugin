# -*- coding: utf-8 -*-
"""verify 입력 폴더 대사 V32~V35(G8 공백 5종). 종전 verify 는 결과 JSON 만 읽어 아래 주입을 모두 통과시켰다.

자료(K-IFRS, 마감전, 세율 0, 2개년). P 가 2024-01-01 S1(USD) 100% 를 1,000,000(1,000 USD x 1,000), S2(원화) 100% 를 500 에 취득.
  환율 USD: 2024 기말 1,000 평균 1,000, 2025 기말 1,200 평균 1,100(취득일 1,000).
  2025 P 가 S2 에 상품 100 판매(원가 75), 기말 S2 보유 80(매출총이익률 25%), 외상 잔액 50.
  손계산 내부거래 상계(2025): 매출 +100, 매출원가 -100, 매입채무 +50, 매출채권 -50.
  미실현 재고: 80 x 25% = 20, 재고자산 -20, 매출원가 +20. 연결 매출원가 = 75 + 20 - 100 + 20 = 15.
주입과 기대 판정
  A 정상: verify exit 0, V32 4행·V34·V35 PASS
  B 엔진 환율 조회 기말·평균 맞바꿈: V32 FAIL
  C 입력 환율표 2025 기말·평균 맞바꿈: V32 REVIEW(평균 1,200 이 기초 1,000·기말 1,100 범위 밖)
  D 취득시 자본 S2 이익잉여금 100 추가(대차 없이): V33 FAIL(S2 2024 이익잉여금 0 + 배당 0 - 100 = -100)
  E 엔진 내부거래 상계 누락: V34 FAIL(매출 -100 등)
  F 엔진 미실현 재고 제거 누락: V35 FAIL(재고자산 +20)
"""
import contextlib
import copy
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec, key  # noqa: E402


def spec():
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금',
          '기준일1': '2024-12-31', '기준일2': '2025-12-31'}
    bal = [['P', '종속기업투자', '종속기업투자', '자산', 1000500, 1000500], ['P', '매출채권', '매출채권', '자산', 0, 50],
           ['P', '현금', '현금및현금성자산', '자산', 99500, 99475], ['P', '자본금', '자본금', '자본-기타', 1100000, 1100000],
           ['P', '매출', '매출액', '수익', 0, 100], ['P', '매출원가', '매출원가', '비용', 0, 75],
           ['S1', '현금', '현금및현금성자산', '자산', 1000, 1000], ['S1', '자본금', '자본금', '자본-기타', 1000, 1000],
           ['S2', '현금', '현금및현금성자산', '자산', 500, 480], ['S2', '재고자산', '재고자산', '자산', 0, 80],
           ['S2', '매입채무', '매입채무', '부채', 0, 50], ['S2', '자본금', '자본금', '자본-기타', 500, 500],
           ['S2', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 0], ['S2', '매출', '매출액', '수익', 0, 30],
           ['S2', '매출원가', '매출원가', '비용', 0, 20]]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['매출채권', '유동자산', 2, ''], ['재고자산', '유동자산', 3, ''],
            ['종속기업투자', '비유동자산', 4, ''], ['매입채무', '유동부채', 5, ''], ['자본금', '자본금', 6, ''], ['이익잉여금', '이익잉여금', 7, ''],
            ['해외사업환산손익', '기타포괄손익누계액', 8, ''], ['매출액', '매출액', 9, ''], ['매출원가', '매출원가', 10, '']]
    s1 = co('S1', '종속', inv='종속기업투자', acq='2024-01-01', cost=1000000)
    s1[3], s1[9] = 'USD', 1000
    return {'설정': st, '회사': [co('P', '지배'), s1, co('S2', '종속', inv='종속기업투자', acq='2024-01-01', cost=500)],
            '취득시 자본': [['S1', '자본금', 1000, ''], ['S2', '자본금', 500, '']], '공시계정': disc, '잔액': bal,
            '환율': [['USD', 1, 1000, 1000, None], ['USD', 2, 1200, 1100, None]],
            '채권채무': [[2, 'P', '매출채권', 50, 'S2', '매입채무', 50, '내부 외상']],
            '수익비용': [[2, 'P', '매출', 100, 'S2', '매출원가', 100, '내부 상품']],
            '미실현_재고': [[2, 'P', 'S2', 80, 0.25, '재고자산', '매출원가', None, '']],
            '개시자본': [[1, '자본금', 1100000], [1, '이익잉여금', 0], [1, '비지배지분', 0]]}


@contextlib.contextmanager
def patched(mod, name, wrap):
    orig = getattr(mod, name)
    setattr(mod, name, wrap(orig))
    try:
        yield
    finally:
        setattr(mod, name, orig)


def codes(rows, res='FAIL'):
    return sorted({r['code'] for r in rows or [] if r['result'] == res})


def main():
    import consol_entries
    import consol_model
    ck = Check('verify 입력 폴더 대사 V32~V35')
    with tmpdir() as td:
        R, rows, code = run_spec(spec(), os.path.join(td, 'A'))
        ck.true('A 정상 verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
        ck.eq('A 연결 매출원가 15', key(R, 'PL.매출원가@2'), 15)
        ck.eq('A 재고자산 60', key(R, 'BS.재고자산@2'), 60)
        ck.true('A V32 환율 PASS 4행(S1 2개년 마감·평균)', sum(1 for r in rows or [] if r['code'] == 'V32' and r['result'] == 'PASS') == 4)
        for c in ('V33', 'V34', 'V35'):
            ck.true(f'A {c} PASS 행 있음', any(r['code'] == c and r['result'] == 'PASS' for r in rows or []))

        def swap_build(orig):
            def build(raw):
                m = orig(raw)
                r0 = m.rate
                m.rate = lambda code, k, kind: r0(code, k, {'close': 'avg', 'avg': 'close'}.get(kind, kind))
                return m
            return build
        with patched(consol_model, 'build', swap_build):
            R, rows, code = run_spec(spec(), os.path.join(td, 'B'))
        ck.true('B 엔진 환율 맞바꿈 V32 FAIL', 'V32' in codes(rows), str(codes(rows)))
        sp = spec()
        sp['환율'][1][2], sp['환율'][1][3] = 1100, 1200
        R, rows, code = run_spec(sp, os.path.join(td, 'C'))
        ck.true('C 입력 환율표 맞바꿈 V32 REVIEW(평균 범위 밖)', any(r['code'] == 'V32' and r['result'] == 'REVIEW' and '범위 밖' in r['name']
                                                         for r in rows or []), str(codes(rows, 'REVIEW')))
        sp = copy.deepcopy(spec())
        sp['취득시 자본'].append(['S2', '이익잉여금', 100, ''])
        R, rows, code = run_spec(sp, os.path.join(td, 'D'))
        ck.true('D 취득시 자본 이익잉여금 오류 V33 FAIL', 'V33' in codes(rows), str(codes(rows)))
        d = [r for r in rows or [] if r['code'] == 'V33' and r['result'] == 'FAIL']
        ck.eq('D V33 차이 -100', d[0]['value'] if d else None, -100)
        with patched(consol_entries, 'ic_entries', lambda orig: (lambda P: None)):
            R, rows, code = run_spec(spec(), os.path.join(td, 'E'))
        ck.true('E 내부거래 상계 누락 V34 FAIL', 'V34' in codes(rows), str(codes(rows)))
        with patched(consol_entries, 'unrealized_inventory', lambda orig: (lambda P: None)):
            R, rows, code = run_spec(spec(), os.path.join(td, 'F'))
        ck.true('F 미실현 재고 제거 누락 V35 FAIL', 'V35' in codes(rows), str(codes(rows)))
        f = [r for r in rows or [] if r['code'] == 'V35' and r['result'] == 'FAIL']
        ck.eq('F V35 차이 20', f[0]['value'] if f else None, 20)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
