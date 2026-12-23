# -*- coding: utf-8 -*-
"""적용기준 정책(consol_policy)과 일반기업회계기준 공시 양식.

합성 P_S1_S2 사례(cases/합성_P_S1_S2/build_case.py)를 같은 입력으로 두 기준에 돌린다.
  1. 적용기준 공란: 결과 JSON 에 정책·양식 키가 없다(기준선 해시 유지 조건)
  2. 일반기업회계기준: verify exit 0, 연결 금액은 K-IFRS 실행과 같고(표시만 바뀜) 공시 줄 구조가 양식 정의 순서대로,
     재무상태표 대차, 소계 재계산, 자본변동표 5구분 기말 = 재무상태표, 영업권 내용연수 미입력 REVIEW
  3. 렌더: 양식 줄 순서, 자본변동표 열, 현금흐름표 말미 순서. soffice 가 있으면 재계산 대조(불일치 0)
  4. 금지 조합은 V01: 일반기준 비지배지분 공정가치, 영업권 내용연수 20년 초과, 적용기준 규약 밖, 양식 밖 표시구분
  5. K-IFRS 허용 선택이지만 엔진 미구현(비지배지분 공정가치)은 V01 이 아니라 REVIEW
  6. 이자·배당 현금흐름 분류가 일반기준 고정 분류와 다르면 REVIEW
"""
import json
import os
import re
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _util import SKILL, SCRIPTS, Check, fails, run_engine, set_settings, set_company, tmpdir  # noqa: E402

import openpyxl  # noqa: E402

import consol_policy  # noqa: E402

CASE = os.path.join(SKILL, 'cases', '합성_P_S1_S2')
ENV = dict(os.environ, PYTHONDONTWRITEBYTECODE='1')
STD_KEY = consol_policy.SETTING_KEY
GAAP = '일반기업회계기준'


def py(*a):
    return subprocess.run([sys.executable, *a], env=ENV, capture_output=True, text=True, encoding='utf-8', errors='replace')


def build(dst, std=None):
    py(os.path.join(CASE, 'build_case.py'), dst)
    if std is not None:
        set_settings(os.path.join(dst, '00_연결구조.xlsx'), {STD_KEY: std})
    return dst


def set_policy(folder, field, value):
    p = os.path.join(folder, '00_연결구조.xlsx')
    wb = openpyxl.load_workbook(p)
    ws = wb['정책']
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == field:
            ws.cell(r, 6).value = value
    wb.save(p)


def set_disc_alt(folder, disc, value):
    p = os.path.join(folder, '00_연결구조.xlsx')
    wb = openpyxl.load_workbook(p)
    ws = wb['공시계정']
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value == disc:
            ws.cell(r, 5).value = value
    wb.save(p)


def v01(rows):
    return [r for r in rows if r['code'] == 'V01' and r['result'] == 'FAIL']


def reviews(rows, field):
    return [r for r in rows if r['code'] == 'P' and r['result'] == 'REVIEW' and f' {field}:' in r['name']]


def col_a(ws):
    return [str(ws.cell(r, 1).value).strip() for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value is not None]



def main():
    C = Check('적용기준 정책·일반기업회계기준 양식')
    form = consol_policy.load_form('kgaap')
    C.true('정책 필드 전부 kgaap_diff 표에 있음', not (set(consol_policy.FIELDS) - set(re.findall(r'^\| `([a-z_]+)`', open(os.path.join(SKILL, 'references', 'kgaap_diff.md'), encoding='utf-8').read(), re.M))), '')
    with tmpdir() as T:
        # 1. 적용기준 공란
        base = build(os.path.join(T, 'ifrs'))
        Ri, rows_i, code_i = run_engine(base, os.path.join(T, 'wi'))
        C.true('K-IFRS(공란) verify exit 0', code_i == 0, '; '.join(fails(rows_i))[:300])
        C.true('K-IFRS(공란) 결과에 정책 키 없음', 'policy' not in Ri['meta'])
        C.true('K-IFRS(공란) 결과에 고정 양식 키 없음', all('form' not in P['fs'] for P in Ri['periods']))

        # 2. 일반기업회계기준
        g = build(os.path.join(T, 'gaap'), GAAP)
        Rg, rows_g, code_g = run_engine(g, os.path.join(T, 'wg'))
        C.true('일반기준 verify exit 0', code_g == 0, '; '.join(fails(rows_g))[:400])
        pol = Rg['meta'].get('policy') or {}
        C.true('결과 정책 적용기준 = 일반기업회계기준', pol.get('standard') == GAAP)
        C.true('양식 값 kgaap', pol.get('forms', {}).get('bs_template') == 'kgaap')
        C.true('정책 금지값 없음(V01 PASS)', not v01(rows_g))
        for Pi, Pg in zip(Ri['periods'], Rg['periods']):
            lab = Pg['label']
            dif = [a for a in set(Pi['cons']) | set(Pg['cons']) if Pi['cons'].get(a, 0) != Pg['cons'].get(a, 0)]
            C.true(f'{lab} 연결 시산 두 기준 동일(표시만 다름)', not dif, str(dif[:5]))
            C.eq(f'{lab} 당기순이익 두 기준 동일', Pg['fs']['ni'], Pi['fs']['ni'], tol=0)
            fv = Pg['fs'].get('form')
            C.true(f'{lab} 고정 양식 값 있음', bool(fv))
            if not fv:
                continue
            bv, pv = fv['bs']['vals'], fv['pl']['vals']
            bt = Pg['fs']['bs_tot']
            C.eq(f'{lab} 자산총계 = 공시 자산 합계', bv['자산총계'], bt['자산'], tol=0)
            C.eq(f'{lab} 부채총계 = 공시 부채 합계', bv['부채총계'], bt['부채'], tol=0)
            C.eq(f'{lab} 자본총계 = 공시 자본 합계', bv['자본총계'], bt['자본'], tol=0)
            C.eq(f'{lab} 대차(자산총계 - 부채와자본총계)', bv['BS차이'], 0, tol=0)
            C.eq(f'{lab} 유동자산 = 당좌 + 재고', bv['유동자산'], bv['당좌자산'] + bv['재고자산'], tol=0)
            C.eq(f'{lab} 지배기업지분 = 5구분 합', bv['지배기업지분'],
                 sum(bv[k] for k in ('자본금', '자본잉여금', '자본조정', '기타포괄손익누계액', '이익잉여금')), tol=0)
            C.eq(f'{lab} 비지배지분 = 엔진 비지배지분', bv['비지배지분'], Pg['fs']['nci']['close'], tol=0)
            C.eq(f'{lab} 영업이익 = 엔진 영업이익', pv['영업이익'], Pg['fs']['pl_sub']['op'], tol=0)
            C.eq(f'{lab} 법인세비용차감전순이익 = 엔진', pv['법인세비용차감전순이익'], Pg['fs']['pl_sub']['pbt'], tol=0)
            C.eq(f'{lab} 당기순이익 = 엔진', pv['당기순이익'], Pg['fs']['ni'], tol=0)
            C.eq(f'{lab} 영업외수익 - 영업외비용 = 세전 - 영업이익', pv['영업외수익'] - pv['영업외비용'],
                 Pg['fs']['pl_sub']['pbt'] - Pg['fs']['pl_sub']['op'], tol=0)
            C.true(f'{lab} 영업권은 무형자산', any(d == '영업권' for d, _ in fv['bs']['leaves'].get('무형자산', [])))
            C.true(f'{lab} 재고자산은 재고자산 구분', any(d == '재고자산' for d, _ in fv['bs']['leaves'].get('재고자산', [])))
            if '금융수익' in fv['cls']:
                C.true(f'{lab} 금융수익은 영업외수익', fv['cls']['금융수익'] == '영업외수익')
            ce = fv['ce']
            for c in ce['cols']:
                C.eq(f'{lab} 자본변동표 {c} 기말 = 재무상태표', ce['close'][c], bv[c], tol=0)
                C.eq(f'{lab} 자본변동표 {c} 기초 + 변동 = 기말', ce['open'][c] + sum(x[c] for x in ce['mv'].values()), ce['close'][c], tol=0)
        form_rows = [r for r in rows_g if '양식]' in r['name']]
        C.true('verify 가 양식 대사 행을 냄(V04·V12·V13)', len(form_rows) > 20 and all(r['result'] == 'PASS' for r in form_rows),
               f'{len(form_rows)}행')
        C.true('영업권 내용연수 미입력 REVIEW(종속기업 2곳)', len(reviews(rows_g, consol_policy.PARAM_GW_LIFE)) == 2)
        C.true('투자주식 장부 기준 미입력 REVIEW(원가로 계산)', bool(reviews(rows_g, 'investment_basis')))
        C.true('영업권 내용연수 미입력 REVIEW 는 상각하지 않음을 안내',
               all('상각하지 않고' in r['name'] for r in reviews(rows_g, consol_policy.PARAM_GW_LIFE)))
        C.true('영업권 상각 미입력이면 상각 분개 없음', all(e['kind'] != '영업권상각' for P in Rg['periods'] for e in P['entries']))
        C.true('이자·배당 분류 불일치 없음(합성 입력)', not reviews(rows_g, 'cf_interest_dividend'))

        # 3. 렌더(양식 줄 순서)
        import consol_render
        out = os.path.join(T, 'gaap.xlsx')
        wg = os.path.join(T, 'wg')
        from _util import input_of
        consol_render.render(os.path.join(wg, 'result.json'), os.path.join(wg, 'verify.json'), out,
                             expect_out=os.path.join(wg, 'render_expect.json'), inp=input_of(wg))
        wb = openpyxl.load_workbook(out)
        sh = {n.split(' ')[0]: wb[n] for n in wb.sheetnames}
        for part, sname in (('bs', '공시BS'), ('pl', '공시PL')):
            labels = [n['label'].strip() for n in form[part]]
            got = [x for x in col_a(sh[sname]) if x in labels]
            C.true(f'{sname} 양식 줄 순서', got == labels, f'{got[:6]}')
        ce_ws = sh['공시CE']
        ce_r = next((r for r in range(1, ce_ws.max_row + 1) if ce_ws.cell(r, 1).value == '과목'), 1)
        ce_head = [ce_ws.cell(ce_r, j).value for j in range(1, 10)]
        C.true('공시CE 열 = 과목 + 5구분 + 지배기업지분 합계 + 비지배지분 + 총계',
               ce_head == ['과목'] + [lab for _, lab in form['ce_cols']] + [form['ce_labels']['owner'], '비지배지분', '총계'], str(ce_head))
        tail = [x for x in col_a(sh['공시CF']) if x in [lab for _, lab in form['cf']['tail']]]
        C.true('공시CF 말미 순서(증감, 환율, 기초, 기말)', tail == [lab for _, lab in form['cf']['tail']], str(tail))
        C.true('공시CI 는 주석 표기', '주석' in str(sh['공시CI'].cell(1, 1).value))
        import consol_recalc
        if consol_recalc.backend()[0]:
            import render_check
            import contextlib
            import io
            with contextlib.redirect_stdout(io.StringIO()):
                rc = render_check.check(out, os.path.join(wg, 'render_expect.json'), wg)
            C.true('일반기준 렌더 재계산 대조 exit 0', rc == 0, f'exit {rc}')

        # 4. 금지 조합 V01
        cases = [
            ('비지배지분 공정가치(일반기준)', lambda f: set_policy(f, 'nci_measurement', 'fair_value'), 'nci_measurement'),
            ('영업권 내용연수 25년', lambda f: set_company(os.path.join(f, '00_연결구조.xlsx'), 'S1', 20, 25), '영업권 내용연수'),
            ('영업권 상각 안 함(일반기준)', lambda f: set_policy(f, 'goodwill_amortization', 'none'), 'goodwill_amortization'),
            ('양식 밖 표시구분', lambda f: set_disc_alt(f, '차입금', '장기부채'), '표시구분'),
        ]
        for i, (name, fn, key) in enumerate(cases):
            f = build(os.path.join(T, f'bad{i}'), GAAP)
            fn(f)
            R, rows, code = run_engine(f, os.path.join(T, f'wb{i}'))
            bad = v01(rows)
            C.true(f'금지 조합 V01: {name}', code == 1 and bad and key in bad[0]['note'], (bad[0]['note'] if bad else 'V01 없음')[:200])
        f = build(os.path.join(T, 'badstd'), 'US-GAAP')
        R, rows, code = run_engine(f, os.path.join(T, 'wbs'))
        C.true('적용기준 규약 밖 V01', code == 1 and v01(rows) and '적용기준' in v01(rows)[0]['note'])

        # 영업권 내용연수 입력 시 REVIEW 없음
        f = build(os.path.join(T, 'life'), GAAP)
        for s in ('S1', 'S2'):
            set_company(os.path.join(f, '00_연결구조.xlsx'), s, 20, 10)
        R, rows, code = run_engine(f, os.path.join(T, 'wl'))
        C.true('영업권 내용연수 입력(10년) 시 미입력 REVIEW 없음', code == 0 and not reviews(rows, consol_policy.PARAM_GW_LIFE))
        C.true('영업권 내용연수 정책 파라미터 기록', R['meta']['policy']['params'].get(consol_policy.PARAM_GW_LIFE, {}).get('S1') == 10)

        # 5. K-IFRS 허용 선택, 엔진 미구현
        f = build(os.path.join(T, 'ifrs_fv'))
        set_policy(f, 'nci_measurement', 'fair_value')
        R, rows, code = run_engine(f, os.path.join(T, 'wif'))
        C.true('K-IFRS 비지배지분 공정가치: V01 아님, exit 0', code == 0 and not v01(rows), '; '.join(fails(rows))[:200])
        C.true('K-IFRS 비지배지분 공정가치: 미반영 REVIEW', bool(reviews(rows, 'nci_measurement')))
        C.true('K-IFRS 덮어쓰기: 동적 양식(고정 양식 키 없음)', all('form' not in P['fs'] for P in R['periods']))
        same = all(Pa['cons'] == Pb['cons'] for Pa, Pb in zip(R['periods'], Ri['periods']))
        C.true('K-IFRS 덮어쓰기: 연결 금액은 현재 엔진 처리 그대로', same)

        # 6. 이자·배당 현금흐름 분류
        f = build(os.path.join(T, 'cf'), GAAP)
        p = os.path.join(f, '01_회사별.xlsx')
        wb = openpyxl.load_workbook(p)
        ws = wb['CF']
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 5).value == '배당금의 지급':
                ws.cell(r, 3).value = '영업'
        wb.save(p)
        R, rows, code = run_engine(f, os.path.join(T, 'wcf'))
        # U05: 일반기업회계기준은 kgaap_fixed 고정이라 배당 지급 줄을 재무활동으로 재분류한다(V20 이자·배당 줄 활동 = 정책)
        acts = {ln['act'] for P in R['periods'] for ln in P['cf']['lines'] if ln['item'] == '배당금의 지급'}
        v20 = [r for r in rows if r['code'] == 'V20' and '배당금의 지급' in r['name']]
        C.true('배당 지급을 영업으로 입력하면 재무활동으로 재분류(U05), V20 PASS', code == 0 and acts == {'재무'} and v20
               and all(r['result'] == 'PASS' for r in v20), '; '.join(fails(rows))[:200] + str(acts))
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
