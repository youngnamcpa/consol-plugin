# -*- coding: utf-8 -*-
"""test_realfix 의 입력 칸·분개가 엑셀에서도 수식으로 이어지는지 본다(허용 범주 밖 상수 0, 값 불일치 0, 순환 참조 0).

  1) test_realfix 사례 중 검증 exit 0 인 실행 전부(이월 실행 포함)
  2) 조합: 기간별 세율 3개 기간(국내·해외), 첫 기간 전 세율 변동, 반월 상각 2개년과 재구성, 지분법 장부와 준비금 전입,
     상계 표시와 PPA·재고 미실현·투자 이연법인세, 해외 첫 기간 전 영업권 손상
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import _util  # noqa: E402
import test_realfix as T  # noqa: E402
import test_render_consts_real as G  # noqa: E402
from _util import tmpdir, Check  # noqa: E402
from _spec import co  # noqa: E402

b, spec = T.b, T.spec
CASH, INV, CAP, RE, SALE, GAAP = T.CASH, T.INV, T.CAP, T.RE, T.SALE, T.GAAP
MCH = ['기계', '유형자산', '자산']
ENDS = {2023: '2023-12-31', 2024: '2024-12-31', 2025: '2025-12-31', 2026: '2026-12-31'}


def ppa(years, tax, acq='2024-08-16', ccy='KRW', unit=None, gaap=None, imp=None, **more):
    """S(60%) 순자산 1,000,000(자본금), 손익 없음. 차액: 토지 1,000,000, 기계 600,000(60개월). 취득일 세율 22%."""
    c = co('S', '종속', share=0.6, inv='종속기업투자', acq=acq, cost=2000000, tax=0.22, gw_life=10 if gaap else None)
    rates = []
    if ccy != 'KRW':
        c[3], c[9] = ccy, 1
        rates = [[ccy, i + 1, 1.2 + 0.1 * i, 1.1 + 0.1 * i] for i in range(len(years))]
    n = len(years)
    st = {GAAP: gaap} if gaap else {}
    if unit:
        st['상각 개월 단위(월/반월, 공란 = 월)'] = unit
    if imp:
        more['영업권손상'] = imp
    if rates:
        more['환율'] = rates
    return spec([ENDS[y] for y in years], [co('P', '지배'), c], [['S', '자본금', 1000000]],
                [b('P', INV, *[2000000] * n), b('P', CAP, *[2000000] * n), b('S', CASH, *[1000000] * n), b('S', CAP, *[1000000] * n),
                 ['S', '토지', '유형자산', '자산'] + [0] * n, ['S'] + MCH + [0] * n],
                설정=st, PPA=[['S', '토지', '토지', 1000000, '비상각', 0, None, None, 0.22],
                            ['S', '기계', '기계', 600000, '상각', 60, '기계상각누계액', '상각비', 0.22]], 기간별세율=tax, **more)


def equity_book():
    """지분법 장부 2개년(순이익 200, 배당 30). 2025 에 지배기업 자본잉여금 500 을 이익잉여금으로 전입."""
    c = co('S', '종속', inv='종속기업투자', acq='2024-01-01', cost=1000, basis='지분법')
    sup = ['주식발행초과금', '자본잉여금', '자본-기타']
    return spec(['2024-12-31', '2025-12-31'], [co('P', '지배'), c], [['S', '자본금', 1000]],
                [b('P', CASH, 1030, 1060), b('P', INV, 1170, 1340), b('P', CAP, 1200, 1200), b('P', sup, 800, 300), b('P', RE, 0, 700),
                 ['P', '지분법손익', '지분법손익', '수익', 200, 200], b('S', CASH, 1170, 1340), b('S', CAP, 1000, 1000), b('S', RE, -30, 140),
                 b('S', SALE, 200, 200)],
                지분법=[['S', 1, 1170, 1000, 0, 200, 0, 0, 0, 0], ['S', 2, 1340, None, None, 200, None, 0, None, 0]],
                배당=[[1, 'S', 'P', 30, 30, None], [2, 'S', 'P', 30, 30, None]],
                개시자본=[[1, '자본금', 1200], [1, '자본잉여금', 800], [1, '이익잉여금', 0], [1, '비지배지분', 0]])


def netting():
    """상계 표시: PPA(S), 재고 미실현(P 에서 S, S 에서 P), 투자 일시적차이(지배기업 몫), 별도 잔액이 함께 있는 경우."""
    c = co('S', '종속', inv='종속기업투자', acq='2024-01-01', cost=1500, tax=0.2, ob='Y', ob_base=1000, ob_rate=0.1)
    on = {'같은 회사 이연법인세 상계 표시(Y/N, 공란 = N)': 'Y'}
    stock = ['재고자산', '기타금융자산', '자산']
    return spec(['2024-12-31'], [co('P', '지배', tax=0.2), c], [['S', '자본금', 1000]],
                [b('P', CASH, 500), b('P', stock, 400), b('P', INV, 1500), ['P', '이연법인세자산', '이연법인세자산', '자산', 100], b('P', CAP, 2500),
                 b('S', CASH, 560), b('S', stock, 300), ['S', '이연법인세자산', '이연법인세자산', '자산', 140], b('S', CAP, 1000)]
                + [['S', '매출원가', '상각비', '비용', 0], ['S', '토지', '유형자산', '자산', 0]], 설정=on,
                PPA=[['S', '토지', '토지', 400, '비상각', 0, None, None, 0.2]],
                미실현_재고=[[1, 'P', 'S', 200, 0.25, '재고자산', '매출원가', None, ''], [1, 'S', 'P', 100, 0.5, '재고자산', '매출원가', None, '']],
                개시자본=[[1, '자본금', 2500], [1, '비지배지분', 0]])


EXTRA = [
    ('세율-3개기간', lambda: ppa((2024, 2025, 2026), [['S', 2, 0.2, None], ['S', 3, 0.25, None]])),
    ('세율-해외', lambda: ppa((2024, 2025, 2026), [['S', 2, 0.2, None]], ccy='USD')),
    ('세율-첫기간전', lambda: ppa((2025, 2026), [['S', 0, 0.2, None], ['S', 2, 0.25, None]])),
    ('세율-첫기간전-해외', lambda: ppa((2025, 2026), [['S', 0, 0.2, None]], ccy='USD', imp=[['S', 0, 100000], ['S', 2, 50000]])),
    ('반월-2개년', lambda: ppa((2024, 2025), [], unit='반월', gaap='일반기업회계기준')),
    ('반월-재구성', lambda: ppa((2025, 2026), [], unit='반월', gaap='일반기업회계기준')),
    ('손상-첫기간전', lambda: ppa((2025,), [], imp=[['S', 0, 100000], ['S', 1, 50000]])),
    ('지분법장부-준비금', equity_book),
    ('상계-조합', netting),
]


def main():
    ck = Check('실제 결산 시험 결함 보정 렌더')
    only = sys.argv[1:]
    with tmpdir() as td:
        cur, runs, quiet = [''], [], Check('엔진')
        o1, o2 = T.run_spec, _util.run_engine

        def rs(sp, w):
            r = o1(sp, w)
            runs.append((cur[0] + os.path.basename(w), w, os.path.join(w, 'input'), r[2]))
            return r

        def re_(inp, w, *a, **k):
            runs[:] = [x for x in runs if x[2] != inp]          # 이월 실행용으로 바꾼 입력 폴더
            r = o2(inp, w, *a, **k)
            runs.append((cur[0] + os.path.basename(w), w, inp, r[2]))
            return r
        T.run_spec, _util.run_engine = rs, re_
        try:
            for fn in (T.t1, T.t2, T.t3, T.t4, T.t5, T.t6, T.t7, T.t8, T.t9, T.t10, T.t11):
                cur[0] = fn.__name__ + '-'
                if not only or fn.__name__ in only:
                    d = os.path.join(td, fn.__name__)
                    os.makedirs(d)
                    fn(quiet, d)
        finally:
            T.run_spec, _util.run_engine = o1, o2
        for n, w, inp, code in runs:
            if code == 0:
                G.gate(ck, n, w, inp)
        for n, f in EXTRA:
            if not only or n in only:
                G.render(ck, n, f(), td)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
