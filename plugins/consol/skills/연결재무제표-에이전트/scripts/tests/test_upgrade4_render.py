# -*- coding: utf-8 -*-
"""test_upgrade4(M21) 사례가 엑셀에서도 수식으로 이어지는지 본다(허용 범주 밖 상수 0, 순환 참조 0, 재계산 대조).

  해외 첫 기간 전 유상증자(자본금 이력 있음·없음), 첫 기간 중 해외 증자(기초 금액 미입력), 해외 종속기업 현금흐름표 순이익 끝전, 비상각 자산 대체 후 상각(당기 대체, 2개년 이월, 대체 뒤 단독 재구성), 다단계 종속기업 묶음 전체 처분
"""
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import test_upgrade4 as T  # noqa: E402
import test_render_consts_real as G  # noqa: E402
from _util import tmpdir, Check  # noqa: E402

CASES = [('A_해외전기증자', lambda: T.spec_a()), ('A4_자본이력없음', lambda: T.spec_a(cap_hist=False)), ('A3_당기증자', T.spec_a3),
         ('C_CF끝전', T.spec_c), ('T1_대체2024', lambda: T.spec_t((2024,))), ('T2_대체2개년', lambda: T.spec_t((2024, 2025))),
         ('T3_대체2025단독', lambda: T.spec_t((2025,))), ('G_묶음처분', T.spec_g)]


def main():
    ck = Check('4차 고도화 렌더')
    only = sys.argv[1:]
    with tmpdir() as td:
        for n, f in CASES:
            if not only or n in only:
                G.render(ck, n, f(), td)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
