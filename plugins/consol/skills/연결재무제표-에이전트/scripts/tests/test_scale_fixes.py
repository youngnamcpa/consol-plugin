# -*- coding: utf-8 -*-
"""실제 규모 종단 시험(종속 24, 관계 3, 3개 기준일)이 찾은 결함의 회귀 테스트. 정답은 아래 손계산(엔진 계산을 정답으로 쓰지 않음).

종전 결함과 이 테스트가 막는 것
  가 블록 번호: 로마 숫자 목록 16개 제한으로 블록 17번째에서 렌더 IndexError. roman(i) 는 상한 없음
  나 연결태그 종속취득대가 두 건(S1, S2 같은 기간 취득): 종속기업마다 태그 합 전체를 되돌려 중복(원래 줄 + 3,800,000, 순현금 줄 이중 차감).
     손계산(원): P 가 2025-01-01 S1 80% 를 1,200,000, S2 60% 를 700,000 에 취득. 취득일 현금 S1 1,500,000, S2 1,000,000
       원래 줄 "종속기업투자의 취득": 회사 합 -1,900,000, 연결범위 +1,900,000, 연결 0
       순현금 줄: 연결범위 = -1,900,000 + 1,500,000 + 1,000,000 = 600,000
       대상회사 공란 행(S2)은 지정 행이 없는 유일한 후보 S2 에 배정되어 같은 결과(REVIEW 없음)
     V44: 원래 줄 연결범위 10 을 순현금 줄로 옮긴(순액 같음) 결과는 FAIL
  다 일부처분 지배기업 장부 변동액 자동 계산 끝전: 취득대가 300,000,001, 80% 에서 60%. 자동 변동액 = 300,000,001 x 0.2 / 0.8 = 75,000,000.25
     를 원 단위로 반올림 75,000,000. 회사 장부는 75,000,001 감소 -> 투자주식 상계 후 잔액 1, V05 FAIL 과 원인 문구(끝전).
     같은 자료에 변동액 -75,000,001 입력이면 V05 통과. 처분손익 금액 칸(33열) 25,000,000 만 넣으면 변동액 = 25,000,000 - 100,000,000 = -75,000,000
     처분손익 금액이 대가 + 변동액과 다르면 V01
  라 지분변동 연도 배당일: P 가 S 60%(2024-01-01, 180M), 2024-07-01 추가취득 80%. S 배당 20M(2024-04-30, P 수취 12M)
     배당일 입력: 비지배 차감 = (1 - 0.6) x 20M = 8M, 불균등배당 REVIEW 없음
     배당일 공란: 이벤트 뒤 배당으로 가정, 비지배 차감 = (1 - 0.8) x 20M = 4M, 안내 INFO
  마 역할 계정 공시 배치(consol_model.role_disc): 종속기업처분손익은 같은 이름·투자처분손익 공시계정이 있으면 그 줄, 없으면 자체 줄과 가정 행.
     PPA 상각비는 감가상각비 줄이 있으면 그 줄. 지분법손익은 자체 줄에 분류 지분법손익
  바 관계기업 입력 V01: 음수 취득대가, 보유 중인 기준일의 보유회사 장부 투자주식 잔액 0, 배당금수익 계정 칸(26열)이 잔액 계정에 없음
  사 양식: K-IFRS 손익계산서 법인세비용은 법인세비용차감전순이익 아래. 포괄손익 비지배 몫 OCI 는 재분류 그룹별
     (소형 사례 비재분류 OCI 15M x 비지배 0.4 = 6M 이 재분류 제외 그룹)
  아 렌더 산출: docProps/app.xml Application 빈 값, 화살표 0, General 서식 숫자 0, #### 위험 0, 모든 기간 0 인 줄 숨김(현금 줄 유지).
     render_check.style_check 는 화살표·openpyxl 흔적·좁은 열을 넣은 사본에서 각각 1 이상
"""
import copy
import datetime as dt
import json
import os
import re
import shutil
import sys
import zipfile

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402

from _util import M, Check, fails, run_engine, tmpdir  # noqa: E402
from _spec import co, run_spec  # noqa: E402
from _case_mini import make, net, vfail  # noqa: E402

D = dt.date


# ------------------------------------------------------------------ 가
def t_roman(C):
    from consol_common import roman
    # roman(i) 의 i 는 0 부터(블록 순번)
    C.true('가 1번 = Ⅰ, 10번 = Ⅹ', roman(0) == 'Ⅰ' and roman(9) == 'Ⅹ')
    C.true('가 11번 = XI, 17번 = XVII, 27번 = XXVII, 49번 = XLIX', [roman(i - 1) for i in (11, 17, 27, 49)] == ['XI', 'XVII', 'XXVII', 'XLIX'])
    C.true('가 1~200번 서로 다름', len({roman(i) for i in range(200)}) == 200)


# ------------------------------------------------------------------ 나
def cf_spec(blank_s2=False):
    st = {'연결실체명': 'P 연결', '지배기업 회사코드': 'P', '기준일1': '2025-12-31', '잔액 기준(마감전/마감후)': '마감전', '이익잉여금 계정': '이익잉여금'}
    bal = [['P', '현금', '현금및현금성자산', '자산', 1_100_000], ['P', '종속기업투자', '종속기업투자', '자산', 1_900_000],
           ['P', '자본금', '자본금', '자본-기타', 3_000_000],
           ['S1', '현금', '현금및현금성자산', '자산', 1_800_000], ['S1', '자본금', '자본금', '자본-기타', 1_000_000],
           ['S1', '이익잉여금', '이익잉여금', '자본-이익잉여금', 500_000], ['S1', '매출', '매출액', '수익', 300_000],
           ['S2', '현금', '현금및현금성자산', '자산', 1_100_000], ['S2', '자본금', '자본금', '자본-기타', 1_000_000],
           ['S2', '매출', '매출액', '수익', 100_000]]
    disc = [['현금및현금성자산', '유동자산', 1, ''], ['종속기업투자', '비유동자산', 2, ''], ['자본금', '자본금', 3, ''],
            ['이익잉여금', '이익잉여금', 4, ''], ['매출액', '매출액', 5, '']]
    cf = [['P', 1, '기초현금', '', '기초현금', 3_000_000, '', ''],
          ['P', 1, '투자', '투자', '종속기업투자의 취득', -1_200_000, '종속취득대가', 'S1'],
          ['P', 1, '투자', '투자', '종속기업투자의 취득', -700_000, '종속취득대가', '' if blank_s2 else 'S2'],
          ['S1', 1, '기초현금', '', '기초현금', 1_500_000, '', ''], ['S1', 1, '영업', '당기순이익', '당기순이익', 300_000, '당기순이익', ''],
          ['S2', 1, '기초현금', '', '기초현금', 1_000_000, '', ''], ['S2', 1, '영업', '당기순이익', '당기순이익', 100_000, '당기순이익', '']]
    return {'설정': st, '회사': [co('P', '지배'), co('S1', '종속', 0.8, '종속기업투자', '2025-01-01', 1_200_000),
                                co('S2', '종속', 0.6, '종속기업투자', '2025-01-01', 700_000)],
            '취득시 자본': [['S1', '자본금', 1_000_000, ''], ['S1', '이익잉여금', 500_000, ''], ['S2', '자본금', 1_000_000, '']],
            '공시계정': disc, '잔액': bal, 'CF': cf}


def line(R, item):
    return next((x for x in R['periods'][0]['cf']['lines'] if x['item'] == item), None)


def t_cf(C, T):
    import consol_cases
    import verify_input
    for tag, blank in (('지정', False), ('공란', True)):
        inp, w = os.path.join(T, f'cf_in_{tag}'), os.path.join(T, f'cf_{tag}')
        consol_cases.materialize(cf_spec(blank), inp)
        R, rows, code = run_engine(inp, w)
        C.true(f'나[{tag}] verify exit 0', code == 0, '; '.join(fails(rows))[:300])
        org = line(R, '종속기업투자의 취득')
        net_ = line(R, '종속기업 취득으로 인한 순현금흐름')
        C.eq(f'나[{tag}] 원래 줄 연결범위 +1,900,000', org and org['scope'], 1_900_000)
        C.eq(f'나[{tag}] 원래 줄 연결 0', org and org['cons'], 0)
        C.eq(f'나[{tag}] 순현금 줄 연결범위 600,000', net_ and net_['scope'], 600_000)
        C.true(f'나[{tag}] V44 PASS', any(r['code'] == 'V44' and r['result'] == 'PASS' for r in rows))
        C.true(f'나[{tag}] 대상 공란 배정 REVIEW 없음', not any(r['result'] == 'REVIEW' and '대상회사 공란' in r['name'] for r in rows))
    # V44: 순액은 같고 줄만 어긋난 결과
    R2 = json.load(open(os.path.join(T, 'cf_지정', 'result.json'), encoding='utf-8'))
    for x in R2['periods'][0]['cf']['lines']:
        if x['item'] == '종속기업투자의 취득':
            x['scope'] -= 10
            x['cons'] -= 10
        elif x is net_ or x['item'] == net_['item']:
            x['scope'] += 10
            x['cons'] += 10
    raw = __import__('consol_io').read_folder(os.path.join(T, 'cf_in_지정'))
    out = []
    verify_input.v44(R2, raw, lambda *a, **k: out.append(a))
    C.true('나 V44 줄 어긋남 FAIL', any(a[1] == 'V44' and a[4] is False for a in out), str(out)[:300])


# ------------------------------------------------------------------ 다
def t_partial(C, T):
    import _case_events as CE
    GAIN = CE.GAIN

    def run(tag, dinv=None, gain_in=None, p_inv=-75_000_001):
        ev = ['S', D(2025, 1, 1), '일부처분', 0.8, 0.6, 100 * M, 'Y', None, None, None, dinv, GAIN]
        if gain_in is not None:
            ev += [None] * (32 - len(ev)) + [gain_in]
        sp = dict(p=0.8, cost=300_000_001, p_inv={2: p_inv}, p_gain={2: 100 * M + p_inv}, events=[tuple(ev)])
        inp = os.path.join(T, 'pd_in_' + tag)
        CE.build(inp, sp)
        return run_engine(inp, os.path.join(T, 'pd_' + tag))
    R, rows, code = run('auto')
    v5 = vfail(rows, 'V05')
    C.true('다 자동 변동액 끝전 V05 FAIL', bool(v5), str(fails(rows))[:200])
    C.true('다 V05 메시지에 끝전 원인', any('끝전' in (r.get('note') or '') + r['name'] for r in rows if r['code'] == 'V05' and r['result'] == 'FAIL'),
           str([r for r in rows if r['code'] == 'V05' and r['result'] == 'FAIL'])[:300])
    R, rows, code = run('book', dinv=-75_000_001)
    C.true('다 장부 변동액 입력 V05 통과', not vfail(rows, 'V05'), str(fails(rows))[:200])
    R, rows, code = run('gain', gain_in=25 * M, p_inv=-75 * M)
    C.true('다 처분손익 금액 칸으로 변동액 = 25M - 100M, verify exit 0', code == 0, str(fails(rows))[:200])
    R, rows, code = run('gainbad', dinv=-75 * M, gain_in=30 * M, p_inv=-75 * M)
    C.true('다 처분손익 금액 != 대가 + 변동액 V01', any('처분손익' in e for e in (R or {}).get('errors', [])) or code != 0,
           str((R or {}).get('errors'))[:200])


# ------------------------------------------------------------------ 라
def div_case(folder, date):
    st = {'기준일1': D(2024, 12, 31)}
    return make(folder, st,
                [('P', 'P', '지배', 'KRW', 0, 1, None, None, None, None, None, None, None, None, 'N', None, None, ''),
                 ('S', 'S', '종속', 'KRW', 0, 0.6, '종속기업투자', D(2024, 1, 1), 180 * M, None, None, None, None, None, 'N', None, None, '')],
                [('S', '자본금', 100 * M, ''), ('S', '이익잉여금', 200 * M, '')],
                [('현금및현금성자산', '유동자산', 1, ''), ('종속기업투자', '비유동자산', 2, ''), ('자본금', '자본금', 3, ''),
                 ('이익잉여금', '이익잉여금', 4, ''), ('매출액', '매출액', 5, ''), ('배당금수익', '금융수익', 6, '')],
                [('P', '현금', '현금및현금성자산', '자산', 62 * M), ('P', '종속기업투자', '종속기업투자', '자산', 250 * M),
                 ('P', '자본금', '자본금', '자본-기타', 300 * M), ('P', '이익잉여금', '이익잉여금', '자본-이익잉여금', 0),
                 ('P', '배당금수익', '배당금수익', '수익', 12 * M),
                 ('S', '현금', '현금및현금성자산', '자산', 330 * M), ('S', '자본금', '자본금', '자본-기타', 100 * M),
                 ('S', '이익잉여금', '이익잉여금', '자본-이익잉여금', 180 * M), ('S', '매출', '매출액', '수익', 50 * M)],
                sheets02={'배당': [(1, 'S', 'P', 20 * M, 12 * M, '배당금수익', '', None, date)]})


def add_event(folder):
    p = os.path.join(folder, '00_연결구조.xlsx')
    wb = openpyxl.load_workbook(p)
    ws = wb['지분변동']
    for j, v in enumerate(('S', D(2024, 7, 1), '추가취득', 0.6, 0.8, 70 * M, 'Y'), 1):
        ws.cell(2, j).value = v
    wb.save(p)


def t_div_date(C, T):
    for tag, date, nd in (('배당일', D(2024, 4, 30), 8 * M), ('공란', None, 4 * M)):
        inp = div_case(os.path.join(T, 'dv_in_' + tag), date)
        add_event(inp)
        R, rows, code = run_engine(inp, os.path.join(T, 'dv_' + tag))
        C.eq(f'라[{tag}] 배당 분개 비지배지분 차감', net(R, 0, '배당', '비지배지분'), nd)
        rev = any(r['result'] == 'REVIEW' and '불균등배당' in r['name'] for r in rows)
        C.true(f'라[{tag}] 불균등배당 REVIEW ' + ('없음' if date else '있음'), rev == (date is None))
        if date is None:
            C.true('라[공란] 배당일 안내 INFO', any(r['result'] == 'INFO' and '배당일' in r['name'] for r in rows))
        else:
            C.true('라[배당일] verify exit 0', code == 0, '; '.join(fails(rows))[:300])


# ------------------------------------------------------------------ 마
def t_role(C):
    import consol_model

    class Mm:
        pass
    m = Mm()
    m.disc_cls = {'기타비용': dict(cls='기타비용'), '종속기업투자처분손익': dict(cls='기타수익'), '감가상각비': dict(cls='판매비와관리비')}
    m.assumptions = []
    C.true('마 종속기업처분손익: 투자처분손익 줄에 배치',
           consol_model.role_disc(m, '종속기업처분손익', '비용', '기타비용', '종속기업처분손익') == '기타비용')
    m.disc_cls = {'종속기업투자처분손익': dict(cls='기타수익'), '감가상각비': dict(cls='판매비와관리비')}
    C.true('마 종속기업처분손익: 같은 성격 줄', consol_model.role_disc(m, '종속기업처분손익', '비용', '종속기업처분손익', '종속기업처분손익')
           == '종속기업투자처분손익')
    C.true('마 PPA 상각비: 감가상각비 줄', consol_model.role_disc(m, 'PPA상각비', '비용', 'PPA상각비', 'PPA상각비') == '감가상각비')
    n0 = len(m.assumptions)
    d = consol_model.role_disc(m, '지분법손익', '수익', '지분법손익', '지분법손익')
    C.true('마 지분법손익: 자체 줄, 분류 지분법손익, 가정 행', d == '지분법손익' and m.disc_cls[d]['cls'] == '지분법손익' and len(m.assumptions) == n0 + 1)


# ------------------------------------------------------------------ 바
def t_assoc(C, T):
    import consol_cases
    _, base, _ = consol_cases.load_case('C-EQM-01')

    def run(tag, f):
        sp = copy.deepcopy(base)
        f(sp)
        R, rows, code = run_spec(sp, os.path.join(T, 'as_' + tag))
        errs = (R or {}).get('errors') or [str(code)]
        return errs
    e = run('neg', lambda sp: sp['회사'][0].__setitem__(8, -1_800_000.0))
    C.true('바 음수 취득대가 V01', any('음수' in x for x in e), str(e)[:200])
    e = run('zero', lambda sp: sp['잔액'][0].__setitem__(5, 0))
    C.true('바 보유 중 장부 투자주식 0 V01', any('잔액 0' in x for x in e), str(e)[:200])
    row = ['S1', 2] + [None] * 23 + ['없는배당계정']
    e = run('divacct', lambda sp: sp.__setitem__('관계기업', [row]))
    C.true('바 배당금수익 계정 칸 미존재 V01', any('없는배당계정' in x for x in e), str(e)[:200])


# ------------------------------------------------------------------ 사, 아
def t_render(C, T):
    import _case_small
    import consol_render
    import render_check
    inp = os.path.join(T, 'sm_in')
    _case_small.build(inp)
    p = os.path.join(inp, '01_회사별.xlsx')
    wb = openpyxl.load_workbook(p)
    ws = wb['잔액']
    ws.append(['P', '미수금', '미수금', '자산', 0, 0])
    wb.save(p)
    w = os.path.join(T, 'sm')
    R, rows, code = run_engine(inp, w)
    C.true('사 소형 사례 verify exit 0', code == 0, '; '.join(fails(rows))[:200])
    g = R['periods'][0]['fs']['ci'].get('oci_nci_grp') or {}
    C.eq('사 비지배 OCI 재분류 제외 그룹 6M', g.get('noreclass'), 6 * M)
    C.eq('사 비지배 OCI 재분류 그룹 0', g.get('reclass'), 0)
    out = os.path.join(T, 'sm.xlsx')
    consol_render.render(os.path.join(w, 'result.json'), os.path.join(w, 'verify.json'), out, expect_out=os.path.join(w, 'render_expect.json'))
    wb = openpyxl.load_workbook(out)
    ci = next(x for x in wb.worksheets if x.title.startswith('공시CI'))
    labs = [(c.row, unnum(c.value)) for c in ci['A'] if c.value]
    r_nr = next((r for r, v in labs if '재분류되지 않는' in v), None)
    r_nci = next((r for r, v in labs if '비지배' in v and '기타포괄' in v), None)
    r_tci = next((r for r, v in labs if v.startswith('총포괄')), None)
    C.true('사 CI 비지배 OCI 가 재분류 제외 그룹 안', r_nr and r_nci and r_tci and r_nr < r_nci < r_tci, str(labs)[:300])
    bs = next(x for x in wb.worksheets if x.title.startswith('공시BS'))
    vals = [str(c.value) for c in bs['A']] + [str(c.value) for c in bs['B']]
    C.true('아 모든 기간 0 인 줄(미수금) 숨김', not any('미수금' in v for v in vals))
    C.true('아 현금 줄 유지', any('현금및현금성자산' in v for v in vals))
    with zipfile.ZipFile(out) as z:
        app = z.read('docProps/app.xml').decode('utf-8')
    C.true('아 app.xml Application 빈 값, openpyxl 없음', '<Application></Application>' in app and 'openpyxl' not in app.lower(), app[-200:])
    gen = [f'{x.title}!{c.coordinate}' for x in wb.worksheets for r in x.iter_rows() for c in r
           if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and c.number_format == 'General']
    C.true('아 General 서식 숫자 0', not gen, str(gen[:5]))
    s0 = render_check.style_check(out, openpyxl.load_workbook(out))
    C.true('아 서식 점검 0(글자·흔적·####)', s0 == dict(glyph=0, trace=0, hash=0), str(s0))
    # 고의 결함 사본: 화살표, openpyxl 저장(흔적), 좁은 열
    bad = os.path.join(T, 'sm_bad.xlsx')
    wb2 = openpyxl.load_workbook(out)
    x = wb2.worksheets[0]
    x['A1'] = 'P 에서 S -> 연결'
    x.column_dimensions['C'].width = 3
    x.cell(row=x.max_row + 2, column=3).value = 123456789     # 공시 금액은 수식이라 재계산 전 값이 없다: 숫자 셀 하나를 둔다
    wb2.save(bad)
    s1 = render_check.style_check(bad, openpyxl.load_workbook(bad))
    C.true('아 고의 결함 사본 화살표 검출', s1['glyph'] >= 1, str(s1))
    C.true('아 고의 결함 사본 openpyxl 흔적 검출', s1['trace'] >= 1, str(s1))
    C.true('아 고의 결함 사본 좁은 열 검출', s1['hash'] >= 1, str(s1))


def unnum(v):
    """공시 과목 앞 번호(Ⅰ. 1. (1)) 를 떼어 낸 과목명."""
    return re.sub(r'^(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|[IVXLC]+|\d+|\(\d+\))\.?\s+', '', str(v).strip())


def t_pl_order(C, T):
    case = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), 'cases', '합성_P_S1_S2')
    import subprocess
    import consol_render
    inp = os.path.join(T, 'syn_in')
    subprocess.run([sys.executable, os.path.join(case, 'build_case.py'), inp], check=True, capture_output=True)
    w = os.path.join(T, 'syn')
    R, rows, code = run_engine(inp, w)
    out = os.path.join(T, 'syn.xlsx')
    consol_render.render(os.path.join(w, 'result.json'), os.path.join(w, 'verify.json'), out, expect_out=os.path.join(w, 'render_expect.json'))
    wb = openpyxl.load_workbook(out)
    pl = next(x for x in wb.worksheets if x.title.startswith('공시PL'))
    labs = {unnum(c.value): c.row for c in pl['A'] if c.value}
    C.true('사 K-IFRS PL 법인세비용차감전순이익 다음 법인세비용, 그 다음 당기순이익',
           labs.get('법인세비용차감전순이익', 99) < labs.get('법인세비용', 0) < labs.get('당기순이익', 0), str(labs)[:300])
    rj = R['periods'][0]['cf']['lines']
    org = next(x for x in rj if x['item'] == '종속기업투자의 취득')
    C.eq('나 합성 2개년 2025 원래 줄 연결 0(중복 되돌림 없음)', org['cons'], 0)


def t_big(C, T):
    """대규모 합성(synth_big K-IFRS 다단계): 엔진·검증만. 종전 V07·V24(다단계 y0 미상·처분 귀속), V19(계정 공유) FAIL 이 없어야 한다."""
    import subprocess
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    inp = os.path.join(T, 'big_in')
    subprocess.run([sys.executable, os.path.join(here, 'synth_big.py'), inp, 'kifrs'], check=True, capture_output=True)
    R, rows, code = run_engine(inp, os.path.join(T, 'big'))
    C.true('대규모 K-IFRS verify exit 0', code == 0, '; '.join(fails(rows))[:400])
    for v in ('V05', 'V07', 'V19', 'V24', 'V44'):
        C.true(f'대규모 {v} FAIL 없음', not vfail(rows, v))
    C.true('대규모 계정 공유 지배력상실 REVIEW', any(r['result'] == 'REVIEW' and '함께 써' in r['name'] for r in rows))
    C.true('대규모 취득 전 기간(S24 기준일1) CF 재요청 없음', not any('S24 기준일1 현금흐름표' in str(q[0]) for q in R['requests']))
    C.true('대규모 블록 25개 이상(기준일1)', len({e['blk'] for e in R['periods'][0]['entries']}) >= 25)
    arrows = [e['memo'] for p in R['periods'] for e in p['entries'] if '->' in (e.get('memo') or '') or '\u2192' in (e.get('memo') or '')]
    C.true('대규모 적요 화살표 0', not arrows, str(arrows[:3]))


def main():
    C = Check('실제 규모 종단 시험 결함 회귀')
    with tmpdir() as T:
        t_roman(C)
        t_cf(C, T)
        t_partial(C, T)
        t_div_date(C, T)
        t_role(C)
        t_assoc(C, T)
        t_render(C, T)
        t_pl_order(C, T)
        t_big(C, T)
    return C.done()


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.exit(main())
