# -*- coding: utf-8 -*-
"""test_upgrade2(M20) 사례가 엑셀에서도 수식으로 이어지는지 본다(허용 범주 밖 상수 0, 순환 참조 0, 재계산 대조).

  금융보증 2개년, 확정연결 설명 차이, 내부거래 차이 원인 행, 재고 중복 평가충당금, 유형자산 상각 개시일·잔여 내용연수·부대비용,
  추가 조정 2개년(이월 상태로 다음 연도 개시)
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import test_upgrade2 as T  # noqa: E402
import test_render_consts_real as G  # noqa: E402
from _util import tmpdir, Check  # noqa: E402


def two_year_ppe():
    """U 사례를 2개년(2024, 2025)으로: 잔여 내용연수 40, 부대비용 60. 2025 S 상각 132(600/60 x 12 + 60/60 x 12)."""
    sp = T.spec_u(rlife=40, cost=60)
    sp['설정'] = dict(sp['설정'], 기준일2='2025-12-31')
    bal = []
    for r in sp['잔액']:
        v = r[4]
        if r[:2] == ['S', '감가상각누계액']:
            v2 = -264
        elif r[:2] == ['S', '감가상각비']:
            v2 = 132
        elif r[:2] == ['S', '이익잉여금']:
            v2 = -132
        elif r[:2] == ['P', '유형자산처분이익']:
            v2 = 0
        elif r[:2] == ['P', '이익잉여금']:
            v2 = 200
        else:
            v2 = v
        bal.append(r + [v2])
    if not any(r[:2] == ['S', '이익잉여금'] for r in bal):
        bal.append(['S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, -132])
    if not any(r[:2] == ['P', '이익잉여금'] for r in bal):
        bal.append(['P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0, 200])
    sp['잔액'] = bal
    return sp


def one_year_2025():
    """2개년 사례의 2025 단독(이월 없음): 추가 조정 기초를 거래일부터 재구성."""
    sp = two_year_ppe()
    sp['설정'] = {k: v for k, v in sp['설정'].items() if k != '기준일2'}
    sp['설정']['기준일1'] = '2025-12-31'
    sp['잔액'] = [r[:4] + [r[5]] for r in sp['잔액']]
    return sp


CASES = [('G_보증', lambda: T.spec_g()), ('C_확정연결', lambda: T.spec_g([[1, '재무상태표', '자산총계', 3000, 1000, '확인'],
                                                                     [2, '손익계산서', '당기순이익', 0, None, '']])),
         ('X_차이', lambda: T.spec_x([3])), ('X3_손익CF', lambda: T.spec_xpl(True)), ('X4_2개년', lambda: T.spec_x2()), ('CF1_환율', lambda: T.spec_cfx()), ('I_충당금', lambda: T.spec_i(50)), ('U1_개시일', lambda: T.spec_u(dstart='2024-07-01')),
         ('U2_잔여', lambda: T.spec_u(rlife=40)), ('U3_부대비용', lambda: T.spec_u(cost=60)), ('U4_2개년', two_year_ppe), ('U5_2025단독', one_year_2025)]


def main():
    ck = Check('2차 고도화 렌더')
    only = sys.argv[1:]
    with tmpdir() as td:
        for n, f in CASES:
            if not only or n in only:
                G.render(ck, n, f(), td)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
