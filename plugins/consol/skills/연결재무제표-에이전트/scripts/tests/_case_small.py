# -*- coding: utf-8 -*-
"""작은 합성 사례 입력(테스트 공용). 국내, 세율 0, 부채 없음. 금액 단위 M.

  P 가 S 를 2024-01-01 에 cost 에 지분율 p 로 취득. S 취득일 자본 자본금 100, 이익잉여금 200 (순자산 300)
  2024: S 순이익 35, 기타포괄손익금융자산 평가이익 15 (주식A 35 에서 50 으로, 비재분류 OCI)
  2025: S 가 주식A 를 55 에 처분. 평가이익 5 를 OCI 로 인식한 뒤 OCI 누계 20 을 이익잉여금으로 직접 대체(OCI 잔액 0)
        S 순이익 20, 배당 10 (P 수취 p x 10)
  P 순이익 2024 50, 2025 40 (배당금수익 p x 10 포함)
잔액은 마감전. 2025 S 이익잉여금 = 200 + 35 - 10 + 20 = 245, OCI 잔액 칸은 0 (행 있음)
"""
import datetime as dt
import os
import sys

import openpyxl

from _util import M, fill, set_settings, consol_io

D = dt.date


def build(folder, p=0.6, cost=250 * M, with_cf=True, cf_periods=(1, 2), std=None, oci_row=True, extra_acq_equity=None):
    consol_io.make_template(folder)
    pth = lambda n: os.path.join(folder, n)
    st = {'연결실체명': 'P 연결(소형 합성)', '지배기업 회사코드': 'P', '기준일1': D(2024, 12, 31), '기준일2': D(2025, 12, 31),
          '이익잉여금 계정': '이익잉여금'}
    if std:
        st['적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'] = std
    set_settings(pth('00_연결구조.xlsx'), st)
    wb = openpyxl.load_workbook(pth('00_연결구조.xlsx'))
    fill(wb['회사'], [
        ('P', '지배 P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
        ('S', '종속 S', '종속', 'KRW', 0, p, '종속기업투자', D(2024, 1, 1), cost, None, None, None, None, None, 'N', None, None, ''),
    ])
    acq = [('S', '자본금', 100 * M, ''), ('S', '이익잉여금', 200 * M, '')] + list(extra_acq_equity or [])
    fill(wb['취득시 자본'], acq)
    fill(wb['공시계정'], [
        ('현금및현금성자산', '유동자산', 1, ''), ('기타금융자산', '비유동자산', 2, ''), ('유형자산', '비유동자산', 3, ''),
        ('영업권', '비유동자산', 4, ''), ('종속기업투자', '비유동자산', 5, ''), ('자본금', '자본금', 6, ''),
        ('기타포괄손익누계액', '기타포괄손익누계액', 7, '비재분류'), ('이익잉여금', '이익잉여금', 8, ''),
        ('매출액', '매출액', 10, ''), ('매출원가', '매출원가', 11, ''), ('배당금수익', '금융수익', 12, '')])
    wb.save(pth('00_연결구조.xlsx'))
    dv = p * 10 * M
    p_cash1 = 750 * M - cost
    bal = [
        ('P', '현금', '현금및현금성자산', '자산', p_cash1, p_cash1 + 40 * M),
        ('P', '종속기업투자', '종속기업투자', '자산', cost, cost),
        ('P', '자본금', '자본금', '자본-기타', 600 * M, 600 * M),
        ('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 100 * M, 150 * M),
        ('P', '매출', '매출액', '수익', 150 * M, 134 * M + (6 * M - dv)),
        ('P', '배당금수익', '배당금수익', '수익', 0, dv),
        ('P', '매출원가', '매출원가', '비용', 100 * M, 100 * M),
        ('S', '현금', '현금및현금성자산', '자산', 135 * M, 200 * M),
        ('S', '주식A', '기타금융자산', '자산', 50 * M, 0),
        ('S', '유형자산', '유형자산', '자산', 165 * M, 165 * M),
        ('S', '자본금', '자본금', '자본-기타', 100 * M, 100 * M),
        ('S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 200 * M, 245 * M),
        ('S', '매출', '매출액', '수익', 100 * M, 80 * M),
        ('S', '매출원가', '매출원가', '비용', 65 * M, 60 * M),
    ]
    if oci_row:
        bal.append(('S', '금융자산평가이익', '기타포괄손익누계액', '자본-OCI누계', 15 * M, 0))
    else:
        # OCI 행 없음(입력 결함 확인용): 같은 금액을 이익잉여금에 두어 대차만 맞춘다
        bal = [r if r[:2] != ('S', '이익잉여금') else r[:4] + (215 * M, 245 * M) for r in bal]
    wb = openpyxl.load_workbook(pth('01_회사별.xlsx'))
    fill(wb['잔액'], bal)
    cf = []
    if with_cf:
        if 1 in cf_periods:
            cf += [('P', 1, '기초현금', '', '기초현금', p_cash1 - 50 * M + cost, '', ''),
                   ('P', 1, '영업', '당기순이익', '당기순이익', 50 * M, '당기순이익', ''),
                   ('P', 1, '투자', '투자', '종속기업투자의 취득', -cost, '종속취득대가', 'S'),
                   ('S', 1, '기초현금', '', '기초현금', 100 * M, '', ''),
                   ('S', 1, '영업', '당기순이익', '당기순이익', 35 * M, '당기순이익', '')]
        if 2 in cf_periods:
            cf += [('P', 2, '기초현금', '', '기초현금', p_cash1, '', ''),
                   ('P', 2, '영업', '당기순이익', '당기순이익', 40 * M, '당기순이익', ''),
                   ('P', 2, '영업', '조정', '배당금수익', -dv, '', ''),
                   ('P', 2, '영업', '배당', '배당금의 수취', dv, '', ''),
                   ('S', 2, '기초현금', '', '기초현금', 135 * M, '', ''),
                   ('S', 2, '영업', '당기순이익', '당기순이익', 20 * M, '당기순이익', ''),
                   ('S', 2, '영업', '배당', '배당금의 지급', -10 * M, '', ''),
                   ('S', 2, '투자', '투자', '기타금융자산의 처분', 55 * M, '', '')]
    fill(wb['CF'], cf)
    wb.save(pth('01_회사별.xlsx'))
    wb = openpyxl.load_workbook(pth('02_내부거래.xlsx'))
    fill(wb['배당'], [(2, 'S', 'P', 10 * M, dv, '배당금수익', '')])
    wb.save(pth('02_내부거래.xlsx'))
    wb = openpyxl.load_workbook(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
    fill(wb['개시자본'], [(1, '자본금', 600 * M), (1, '이익잉여금', 100 * M), (1, '비지배지분', 0)])
    wb.save(pth(os.path.join('04_전기연결', '개시자본.xlsx')))
    return folder


def render_gate(R_dir, out):
    """엑셀 렌더 + (재계산 엔진이 있으면) 렌더 게이트. 반환 (exit 또는 None, 산출 경로)."""
    import contextlib
    import io
    import consol_render
    from _util import input_of
    consol_render.render(os.path.join(R_dir, 'result.json'), os.path.join(R_dir, 'verify.json'), out,
                         expect_out=os.path.join(R_dir, 'render_expect.json'), inp=input_of(R_dir))
    import consol_recalc
    if consol_recalc.backend()[0] is None:
        return None, out
    import render_check
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc = render_check.check(out, os.path.join(R_dir, 'render_expect.json'), R_dir)
    if rc and os.environ.get('RGDBG'):
        sys.stderr.write(buf.getvalue())
    return (rc, buf.getvalue()), out
