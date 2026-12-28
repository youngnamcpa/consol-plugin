# -*- coding: utf-8 -*-
"""렌더 수식화(원천 밖 숫자 상수 0)와 게이트 실패 문구. 회사명·금액은 모두 합성.

실무 입력에서 상수로 남던 줄을 종류별로 작은 입력으로 다시 만들고, 엑셀 렌더 뒤
허용 범주(엔진 독립 재계산, 가정 칸) 밖 숫자 상수 0, 값 불일치 0, 열 너비 위험 0, 순환 참조 0 을 본다.

  가 첫 기간 전 추가취득(이월 없음): 구간별 PPA 상각·비지배지분·지분변동 재구성, 미실현재고 기초 입력·음수 이익률·
     같은 적요로 묶인 분개, 배당 구분 '보통주', 수기조정
  나 2개년: 당기 취득 종속기업(취득관련원가, 취득 현금), PPA 세율 0 항목과 누계 반올림 세효과, 비재분류 기타포괄손익 비지배 몫,
     하향 미실현재고 이월
  다 내부 대손충당금·사채·리스 2개년과 단독(개시 재구성)   라 상각 자산 내부거래 뒤 외부 처분
  마 비상각 PPA 실현 2개년, 단독(개시 재구성), 해외            바 영업권 손상
  사 실패 문구: 값 불일치, 수식 오류, 원천 밖 상수(범주), 열 너비, 재계산 미실시를 따로 센다
"""
import contextlib
import io
import json
import os
import re
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402

from _util import tmpdir, fails, Check  # noqa: E402
from _spec import co, run_spec  # noqa: E402
import consol_recalc  # noqa: E402
import consol_render  # noqa: E402
import render_check  # noqa: E402
import test_gw_impairment as T_gw  # noqa: E402
import test_ict_types as T_ict  # noqa: E402
import test_ppa_realization as T_ppa  # noqa: E402

ALLOWED = ('엔진 독립 재계산: ', '가정 칸: ')


def settings(*dates):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    st.update({f'기준일{i}': d for i, d in enumerate(dates, 1)})
    return st


def discs(bal, *more):
    names = list(dict.fromkeys([r[2] for r in bal] + ['영업권', '비지배지분'] + list(more)))
    return [[d, '', i, '비재분류' if d == '기타포괄손익누계액' else ''] for i, d in enumerate(names, 1)]


def bal_rows(table):
    return [[c, a, d, t] + list(v) for c, a, d, t, *v in table]


def spec_pre():
    """가. FY2025 단독. S1 2023-01-01 70% 취득, 2024-07-01 10% 추가취득."""
    bal = bal_rows([
        ('P', '현금', '현금및현금성자산', '자산', 800), ('P', '재고자산', '재고자산', '자산', 300),
        ('P', '종속기업투자', '종속기업투자', '자산', 1150), ('P', '자본금', '자본금', '자본-기타', 2000),
        ('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 150), ('P', '매출', '매출액', '수익', 300),
        ('P', '배당금수익', '금융수익', '수익', 80), ('P', '매출원가', '매출원가', '비용', 280),
        ('S1', '현금', '현금및현금성자산', '자산', 1000), ('S1', '설비', '유형자산', '자산', 600),
        ('S1', '감가상각누계액', '유형자산', '자산', -100), ('S1', '자본금', '자본금', '자본-기타', 1000),
        ('S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 400), ('S1', '매출', '매출액', '수익', 500),
        ('S1', '매출원가', '매출원가', '비용', 380), ('S1', '감가상각비', '판매비와관리비', '비용', 20)])
    return {'설정': settings('2025-12-31'),
            '회사': [co('P', '지배', tax=0.2), co('S1', '종속', share=0.7, inv='종속기업투자', acq='2023-01-01', cost=1000, tax=0.2)],
            '취득시 자본': [['S1', '자본금', 1000, ''], ['S1', '이익잉여금', 200, '']],
            '공시계정': discs(bal, '이연법인세자산', '이연법인세부채', '법인세비용', '기타자본구성요소'), '잔액': bal,
            'PPA': [['S1', '설비', '설비', 301, '상각', 60, '감가상각누계액', '감가상각비', 0.2]],
            '지분변동': [['S1', '2024-07-01', '추가취득', 0.7, 0.8, 150, 'Y', None, None, None, 150]],
            '미실현_재고': [[1, 'S1', 'P', 200, 0.2, '재고자산', '매출원가', 30, ''], [1, 'S1', 'P', 55, 0.4, '재고자산', '매출원가', 11, ''],
                        [1, 'P', 'S1', 100, -0.1, '재고자산', '매출원가', None, '']],
            '배당': [[1, 'S1', 'P', 100, 80, '배당금수익', '', '보통주', '2025-03-31']],
            '수기조정': [[1, '', 'FY2025', '매출 순액 표시', '매출', '', 10, None, '', ''], [1, '', 'FY2025', '매출 순액 표시', '매출원가', '', None, 10, '', ''],
                      [1, 'S1', 'FY2025', '상각비 과대 환원', '감가상각누계액', '', 5, None, '', 'Y'],
                      [1, 'S1', 'FY2025', '상각비 과대 환원', '감가상각비', '', None, 5, '', 'Y']]}


def spec_two():
    """나. FY2024, FY2025. S1 2023 취득(기타포괄손익 비재분류), S2 2025-07-01 취득(투자주식에 취득관련원가 20 자본화)."""
    bal = bal_rows([
        ('P', '현금', '현금및현금성자산', '자산', 800, 320), ('P', '종속기업투자', '종속기업투자', '자산', 700, 700),
        ('P', '종속기업투자2', '종속기업투자', '자산', 0, 520), ('P', '자본금', '자본금', '자본-기타', 1400, 1400),
        ('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 50, 100), ('P', '매출', '매출액', '수익', 250, 240),
        ('P', '매출원가', '매출원가', '비용', 200, 200),
        ('S1', '현금', '현금및현금성자산', '자산', 700, 780), ('S1', '재고자산', '재고자산', '자산', 100, 100),
        ('S1', '금융자산', '기타금융자산', '자산', 200, 230), ('S1', '감가상각누계액', '유형자산', '자산', 0, 0),
        ('S1', '자본금', '자본금', '자본-기타', 800, 800), ('S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 100, 150),
        ('S1', '평가이익', '기타포괄손익누계액', '자본-OCI누계', 50, 80), ('S1', '매출', '매출액', '수익', 400, 420),
        ('S1', '매출원가', '매출원가', '비용', 350, 340), ('S1', '감가상각비', '판매비와관리비', '비용', 0, 0),
        ('S2', '현금', '현금및현금성자산', '자산', 0, 530), ('S2', '자본금', '자본금', '자본-기타', 0, 500),
        ('S2', '매출', '매출액', '수익', 0, 90), ('S2', '매출원가', '매출원가', '비용', 0, 60)])
    cf = [['P', 1, '기초현금', '', '기초현금', 750, '', ''], ['P', 1, '영업', '당기순이익', '당기순이익', 50, '당기순이익', ''],
          ['S1', 1, '기초현금', '', '기초현금', 650, '', ''], ['S1', 1, '영업', '당기순이익', '당기순이익', 50, '당기순이익', ''],
          ['P', 2, '기초현금', '', '기초현금', 800, '', ''], ['P', 2, '영업', '당기순이익', '당기순이익', 40, '당기순이익', ''],
          ['P', 2, '투자', '투자', '종속기업투자의 취득', -520, '종속취득대가', 'S2'],
          ['S1', 2, '기초현금', '', '기초현금', 700, '', ''], ['S1', 2, '영업', '당기순이익', '당기순이익', 80, '당기순이익', ''],
          ['S2', 2, '기초현금', '', '기초현금', 500, '', ''], ['S2', 2, '영업', '당기순이익', '당기순이익', 30, '당기순이익', '']]
    return {'설정': settings('2024-12-31', '2025-12-31'),
            '회사': [co('P', '지배', tax=0.2), co('S1', '종속', share=0.75, inv='종속기업투자', acq='2023-01-01', cost=700, tax=0.2),
                   co('S2', '종속', share=1, inv='종속기업투자2', acq='2025-07-01', cost=500, tax=0.2)],
            '취득시 자본': [['S1', '자본금', 800, ''], ['S2', '자본금', 500, '']],
            '공시계정': discs(bal, '이연법인세자산', '이연법인세부채', '법인세비용', '취득관련원가'), '잔액': bal, 'CF': cf,
            'PPA': [['S1', '고객관계', '금융자산', 101, '상각', 36, '감가상각누계액', '감가상각비', 0.21],
                    ['S1', '기술', '금융자산', 53, '상각', 60, '감가상각누계액', '감가상각비', 0]],
            '취득대가': [['S2', '현금', 500, '', '', '', ''], ['S2', '취득관련원가', 20, '', '', '', '']],
            '미실현_재고': [[1, 'P', 'S1', 60, 0.25, '재고자산', '매출원가', 8, ''], [2, 'P', 'S1', 90, 0.3, '재고자산', '매출원가', None, '']]}


def render(ck, name, spec, td, scale=1):
    """엔진, 검증, 렌더, 게이트. 반환 (엑셀 경로, 기대값 경로, 작업 폴더, 허용 밖 상수 범주별 수)."""
    wd = os.path.join(td, name)
    R, rows, code = run_spec(spec, wd)
    ck.true(f'{name} verify exit 0', code == 0, str(fails(rows)[:3]) if rows else str(code))
    if code != 0:
        return None
    return gate(ck, name, wd, os.path.join(wd, 'input'))


def gate(ck, name, wd, inp):
    """계산·검증이 끝난 작업 폴더를 렌더하고 게이트를 돌린다."""
    out, ej = os.path.join(wd, 'o.xlsx'), os.path.join(wd, 'render_expect.json')
    consol_render.render(os.path.join(wd, 'result.json'), os.path.join(wd, 'verify.json'), out, expect_out=ej, inp=inp)
    d = json.load(open(os.path.join(wd, 'render_const.json'), encoding='utf-8'))
    by = {}
    for s, _, k in d['cells']:
        if s not in d['source'] and not k.startswith(ALLOWED):
            by[k] = by.get(k, 0) + 1
    ck.true(f'{name} 원천 밖 상수 0', not by, str(by))
    n, ex = cycles(out)
    ck.true(f'{name} 순환 참조 0', n == 0, f'{n} {ex}')
    if consol_recalc.backend()[0] is not None:
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = render_check.check(out, ej, wd)
        ck.true(f'{name} 렌더 게이트 exit 0', rc == 0, next((x for x in buf.getvalue().splitlines() if x.startswith('렌더 게이트')), '')[:200])
    return out, ej, wd, by


REF = re.compile(r"(?:'([^']+)'!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\d(])")


def cycles(path):
    """수식 참조 그래프의 순환 수. 범위는 안의 모든 칸을 참조로 본다(엑셀과 같은 기준)."""
    from openpyxl.utils import column_index_from_string as ci
    wb = openpyxl.load_workbook(path)
    F = {(ws.title, c.row, c.column): c.value for ws in wb for row in ws.iter_rows() for c in row
         if isinstance(c.value, str) and c.value.startswith('=')}
    col = {}
    for s, r, c in F:
        col.setdefault((s, c), []).append(r)

    def deps(k):
        for m in REF.finditer(re.sub(r'"[^"]*"', '', F[k])):
            t = m[1] or k[0]
            if m[4]:
                for c in range(ci(m[2]), ci(m[4]) + 1):
                    yield from ((t, r, c) for r in col.get((t, c), ()) if int(m[3]) <= r <= int(m[5]))
            elif (t, int(m[3]), ci(m[2])) in F:
                yield (t, int(m[3]), ci(m[2]))
    seen, n, ex = {}, 0, ''
    for k0 in F:
        if k0 in seen:
            continue
        seen[k0] = 1
        stack = [(k0, deps(k0))]
        while stack:
            k, it = stack[-1]
            nx = next(it, None)
            if nx is None:
                seen[k] = 2
                stack.pop()
            elif seen.get(nx) == 1:
                n, ex = n + 1, ex or f'{nx[0]} {nx[1]}행'
            elif nx not in seen:
                seen[nx] = 1
                stack.append((nx, deps(nx)))
    return n, ex


def scaled(spec, k):
    """금액 배율(열 너비 확인용)."""
    s = {a: ([list(r) for r in b] if isinstance(b, list) else dict(b)) for a, b in spec.items()}
    for r in s['잔액']:
        r[4:] = [v * k for v in r[4:]]
    for sh, cols in (('취득시 자본', (2,)), ('PPA', (3,)), ('미실현_재고', (3, 7)), ('배당', (3, 4)), ('수기조정', (6, 7)), ('지분변동', (5, 10)), ('회사', (8,))):
        for r in s.get(sh, []):
            for c in cols:
                if len(r) > c and r[c]:
                    r[c] = r[c] * k
    return s


def messages(ck, base, td):
    """사. 한 가지씩 망가뜨린 사본으로 실패 문구가 그 원인만 말하는지 본다."""
    ft = getattr(render_check, 'fail_text', None)
    ck.true('실패 문구 함수 있음', ft is not None)
    if ft is None or base is None or consol_recalc.backend()[0] is None:
        return
    out, ej, wd, _ = base
    exp = json.load(open(ej, encoding='utf-8'))
    const = json.load(open(os.path.join(wd, 'render_const.json'), encoding='utf-8'))

    def run(tag, edit=None, shift=0, cat=None):
        d = os.path.join(td, 'msg_' + tag)
        os.makedirs(d)
        x, e = os.path.join(d, 'o.xlsx'), os.path.join(d, 'render_expect.json')
        wb = openpyxl.load_workbook(out)
        cell = edit(wb) if edit else None
        wb.save(x)
        consol_render.strip_app_props(x)
        ex = [list(r) for r in exp]
        ex[0][2] += shift
        json.dump(ex, open(e, 'w', encoding='utf-8'), ensure_ascii=False)
        c2 = dict(const, cells=const['cells'] + ([[cell[0], cell[1], cat]] if cat else []))
        json.dump(c2, open(os.path.join(d, 'render_const.json'), 'w', encoding='utf-8'), ensure_ascii=False)
        with contextlib.redirect_stdout(io.StringIO()):
            rc = render_check.check(x, e, d)
        return rc, ft()

    def free(wb, v, fmt='#,##0', width=None):
        ws = next(w for w in wb if w.title not in const['source'])
        c = ws.cell(ws.max_row + 3, 2)
        c.value, c.number_format = v, fmt
        if width:
            ws.column_dimensions['B'].width = width
        return ws.title, c.coordinate
    words = ('값 불일치', '수식 오류', '원천 밖 상수', '열 너비')

    def only(label, got, word, extra=''):
        rc, txt = got
        ck.true(f'{label} 문구', rc == 1 and word in txt and extra in txt and not any(w in txt for w in words if not word.startswith(w)), f'exit {rc}: {txt}')
    only('값 불일치', run('val', shift=7), '값 불일치 1건')
    only('수식 오류', run('err', lambda wb: free(wb, '=1/0')), '수식 오류 1건')
    only('원천 밖 상수', run('cst', lambda wb: free(wb, 5), cat='미완 분개: 가공종류'), '원천 밖 상수 1건', '미완 분개: 가공종류 1')
    rc, txt = run('wid', lambda wb: free(wb, '=10^15', width=8))
    ck.true('열 너비 문구', rc == 1 and '열 너비' in txt and '값 불일치' not in txt and '원천 밖 상수' not in txt, f'exit {rc}: {txt}')
    keep = consol_recalc.recalc
    try:
        consol_recalc.recalc = lambda *a, **k: None
        with contextlib.redirect_stdout(io.StringIO()):
            rc = render_check.check(out, ej, wd)
    finally:
        consol_recalc.recalc = keep
    ck.true('재계산 미실시 문구, exit 3', rc == 3 and '재계산 미실시' in ft() and '불일치' not in ft(), f'exit {rc}: {ft()}')


def main():
    ck = Check('렌더 수식화와 게이트 문구')
    with tmpdir() as td:
        base = render(ck, '가', spec_pre(), td)
        render(ck, '가-큰금액', scaled(spec_pre(), 10 ** 12), td)
        render(ck, '나', spec_two(), td)
        render(ck, '다', T_ict.spec(), td)
        render(ck, '다-단독', T_ict.spec(years=(2,)), td)
        render(ck, '라', T_ict.spec_ppe(), td)
        render(ck, '마', T_ppa.spec(), td)
        render(ck, '마-단독', T_ppa.spec(years=(2,)), td)
        render(ck, '마-해외', T_ppa.spec(ccy='USD'), td)
        render(ck, '바', T_gw.spec(imp=[['S1', 2, 50, None, '']]), td)
        messages(ck, base, td)
    return ck.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
