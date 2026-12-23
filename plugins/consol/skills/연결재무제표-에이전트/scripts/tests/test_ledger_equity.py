# -*- coding: utf-8 -*-
"""원천 스캔 4단계: 지분과 연결범위(L30 추가취득·처분, L31 증자·감자·자기주식, L33 신규 출자, L34 청산·지배력 상실, L37 취득일 순자산).

정답은 엔진 입력(합성 spec, 사례 입력)의 지분변동 시트 행과 회사 시트 취득일·처분일이다. 생성기 _ledger_synth_equity 가 그 입력에서
회사별 분개장(형식 A1, A1D, A2, B1, M)·시산표·거래처 목록·투자주식 명세·주주명부·취득일 시산표를 거꾸로 만들고, 스캔 결과를 정답과 대조한다.

  가 synth_random 지분변동(추가취득, 일부처분, 유상증자) seed 여러 개와 기준일별 실행: 행 = 정답, 더 있는 행 0, 신규 취득·취득시 자본 = 정답
  나 직접 만든 사례(불균등 유상증자 + 무상증자, 잔여지분이 남는 지배력 상실, 청산 적요가 있는 전부 처분, 기중 신규 취득과 취득일 시산표)를
     보유회사 분개장 형식 5가지로: 행·회사 신규·처분·취득시 자본·징후 = 정답. 잡음(목록 밖 출자, 비슷한 이름, 금융자산 매입,
     '가지급금 청산' 적요, 날마다 다시 시작하는 전표번호, 거래처가 적요에만 있는 장부)에서 더 있는 행 0
  다 명세·명부가 없으면 지분율 전후는 비우고 여쭙는다(종료 코드 3). 청산 적요로 전부 처분, 잔여지분 대체로 지배력 상실은 그대로 찾는다
  라 취득일 시산표가 없으면 기초 잔액 + 취득일까지 분개로 재구성(손익은 이익잉여금 줄에 더함)
  마 사례 입력(지배력 상실, 유상감자·결손보전, 자기주식취득, 주식배당·무상증자, 대가 0 유상증자, 일부처분, 추가취득, 단계취득,
     신주발행비, 관계기업 증자, 비현금 대가) 역생성 대조. 투자주식 계정 이름이 사전에 없어도 입력 회사 시트 계정으로 찾음
  바 낱말 단위 회사 이름 찾기(비슷한 이름 제외), 청산 적요 판정, 처분손익 계정 판정, 조사
  사 apply: 확인 표시한 행만 옮김, --yes 없으면 그대로, 회사 시트는 같은 회사코드 행의 빈 칸만 채우고 다른 값은 보고만, 두 번째는 같은 행 건너뜀
  아 CLI equity 종료 코드(0, 3, 거래처 사전 없으면 2), 확인용 엑셀 서식(머리행 검은 바탕, 금액 형식, 확인 칸 키인 색, 차이 행),
     여쭐 내용·엑셀 문구 금지 표현 0건, 입력 시트에 같은 행이 있으면 표시
  자 과거 이력(equity --history, 최초 연결): 여러 연도 지배기업 분개장(또는 투자주식 계정별원장만)과 종속기업 분개장으로
     설립 출자, 취득, 유상증자(짝), 추가취득, 무상증자(피투자회사만), 일부처분, 설립 뒤 전부 처분 이력 = 생성기 정답(엔진을 쓰지 않는 독립 계산),
     개시일 전·당기 구간, 누계, 금융자산 잡음 제외, 설립인지 애매한 취득은 여쭘(종료 코드 3), 확인용 엑셀 서식과 문구
"""
import copy
import datetime as dt
import json
import os
import random
import re
from collections import defaultdict
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
SKILL = os.path.dirname(SCRIPTS)
sys.path.insert(0, HERE)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

from _util import tmpdir, Check  # noqa: E402
import _ledger_synth as G  # noqa: E402
import _ledger_synth_equity as GE  # noqa: E402
import synth_random as SR  # noqa: E402
from ledger import draft as D  # noqa: E402
from ledger.cmd_parse import scan  # noqa: E402
from ledger import cmd_party, cmd_equity  # noqa: E402
from ledger.equity import Names, Scanner, LIQ_STRONG, LIQ_WEAK, josa  # noqa: E402
from ledger.party import PartyDict  # noqa: E402

PY = sys.executable
CLI = os.path.join(SCRIPTS, 'consol_ledger.py')
NOOP = ('무상증자', '주식배당', '무상감자', '결손보전', '이익소각')
PAID = ('유상증자', '유상감자', '자기주식취득', '자기주식처분')
SYN = dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=False, div=True, ic_inv=False, ic_ppe=False, events=True, multi=False, assoc=True,
                                       pref=False, cc=False))
SYN_NOEV = dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=False, div=True, ic_inv=False, ic_ppe=False, events=False, multi=False,
                                            assoc=True, pref=False, cc=False))
BAN = [r'누락', r'재요청', r'임의값', r'FAIL', r'치명', r'결함', r'V\d{2}', r'\.xlsx', r'\.json', r'[a-z]+_[a-z_]+', r'[—→←⇒]',
       r'입니다\.?$', r'exit', r'경로', r'[/\\][^ ]+[/\\]', r'L\d{2}']
CASES = ['C-CHG-17', 'C-NCI-63', 'C-CHG-68', 'C-NCI-62', 'C-CHG-66', 'C-GAAP-28', 'C-CHG-57', 'C-ACQ-130', 'C-CHG-03', 'C-NCI-60', 'C-EQM-12',
         'C-DTX-53', 'C-CHG-79', 'C-CHG-28']


def _close(a, b, t=1e-6):
    if a is None or b is None:
        return a is None and b is None
    return abs(float(a) - float(b)) <= t


def compare(out, truth):
    """스캔 결과(지분스캔.json)와 생성기 정답 대조. 반환 틀린 내용 목록."""
    bad = []
    rows = [x['값'] for x in out['지분변동']]
    used = set()
    newd = {n['회사']: n['일자'] for n in truth['new'] if not n.get('단계')}
    for T in truth['events']:
        m = [i for i, v in enumerate(rows) if v[0] == T['회사'] and v[1] == T['일자'] and v[2] == T['유형']]
        if len(m) != 1:
            bad.append(f"행 {T['회사']} {T['일자']} {T['유형']} {len(m)}건")
            continue
        i = m[0]
        used.add(i)
        v = rows[i]

        def chk(lbl, got, exp):
            if not _close(got, exp):
                bad.append(f"{T['회사']} {T['유형']} {lbl} {got} 기대 {exp}")
        chk('대가', v[5], T['대가'])
        if v[6] != T['현금']:
            bad.append(f"{T['회사']} {T['유형']} 현금 여부 {v[6]} 기대 {T['현금']}")
        if (T['유형'] in PAID or T['유형'] in NOOP) and not T.get('장부없음'):
            chk('순자산 변동', v[7], T['순자산'])
        if T['변동'] is not None:
            chk('투자주식 변동', v[10], T['변동'])
        if T['손익'] is not None:
            chk('처분손익', v[32], T['손익'])
            if v[11] != T['손익계정']:
                bad.append(f"{T['회사']} 처분손익 계정 {v[11]} 기대 {T['손익계정']}")
        elif v[32] not in (None, 0):
            bad.append(f"{T['회사']} 처분손익 {v[32]} 기대 없음")
        if T['유형'] == '유상증자' and T['발행비'] is not None:
            chk('신주발행비', v[33], T['발행비'])
        if T['유형'] == '단계취득':
            chk('이전 보유지분 장부금액', v[15], T['이전장부'])
            if T['분류'] == '관계기업' and v[13] != '관계기업':
                bad.append(f'단계취득 분류 {v[13]}')
        if T['유형'] == '지배력상실' and T['잔여금액']:
            chk('잔여지분 장부금액', v[31], T['잔여금액'])
            if v[30] != T['잔여계정']:
                bad.append(f'잔여지분 계정 {v[30]}')
        known = T['첫'] and not (T['회사'] in newd and newd[T['회사']] <= T['일자'] and T['유형'] != '단계취득')
        if known and truth.get('statements', True):
            chk('지분율 전', v[3], T['전'])
        elif v[3] is not None and not _close(v[3], T['전']):
            bad.append(f"{T['회사']} 지분율 전 {v[3]} 기대 {T['전']} 또는 공란")
        if T['끝'] and T['유형'] not in NOOP and truth.get('statements', True):
            chk('지분율 후', v[4], T['후'])
        elif v[4] is not None and not _close(v[4], T['후']):
            bad.append(f"{T['회사']} 지분율 후 {v[4]} 기대 {T['후']} 또는 공란")
    extra = [rows[i][:3] for i in range(len(rows)) if i not in used]
    if extra:
        bad.append(f'더 있는 행 {extra}')
    co = out['회사']
    new = sorted((x['값'][0], x['값'][7], x['값'][8]) for x in co if x['구분'] == '신규')
    exp = sorted((n['회사'], n['일자'], n['취득대가']) for n in truth['new'])
    if new != exp:
        bad.append(f'신규 {new} 기대 {exp}')
    for n in truth['new']:
        x = next((x for x in co if x['구분'] == '신규' and x['값'][0] == n['회사']), None)
        if x and truth.get('statements', True):
            want = None if n['뒤이벤트'] else n['지분율']
            if not _close(x['값'][5], want):
                bad.append(f"신규 지분율 {n['회사']} {x['값'][5]} 기대 {want}")
    dis = sorted((x['값'][0], x['값'][10], x['값'][11]) for x in co if x['구분'] == '처분')
    expd = sorted((d['회사'], d['일자'], d['처분대가']) for d in truth['disposals'])
    if dis != expd:
        bad.append(f'처분 {dis} 기대 {expd}')
    if truth.get('statements', True):
        for d in truth['disposals']:
            x = next((x for x in co if x['구분'] == '처분' and x['값'][0] == d['회사']), None)
            if x and not _close(x['값'][18], d['잔여']):
                bad.append(f"잔여 지분율 {d['회사']} {x['값'][18]} 기대 {d['잔여']}")
    aq = {}
    for a in out['취득시자본']:
        aq.setdefault(a['값'][0], {})[a['값'][1]] = a['값'][2]
    for S, m in truth['acq_eq'].items():
        if aq.get(S) != m:
            bad.append(f'취득시 자본 {S} {aq.get(S)} 기대 {m}')
    sg = out['징후']
    for x in truth['ext']:
        if not any(s['내용'] == '연결회사 목록에 없는 곳 출자' and x['이름'] in s['이름'] for s in sg):
            bad.append('목록 밖 출자 징후 없음')
    for x in truth['similar']:
        if not any(s['내용'] == '비슷한 이름 확인' and x['이름'] in s['이름'] and s['판정'] == '후보' for s in sg):
            bad.append('비슷한 이름 징후 없음')
    liq = {d['회사'] for d in truth['disposals'] if d['청산']}
    got = {s['대상회사'] for s in sg if s['내용'] == '청산 관련 적요'}
    if liq != got:
        bad.append(f'청산 징후 {got} 기대 {liq}')
    return bad


def pipeline(sp, T, K=None, seed=0, inp=None, **kw):
    mp, truth = GE.build_eq(sp, os.path.join(T, 'src'), K=K, seed=seed, **kw)
    truth['statements'] = kw.get('statements', 'both') is not None
    W = os.path.join(T, 'work')
    rep = scan(mp, W)
    if rep['종료코드'] not in (0,):
        return None, truth, W, f"parse {rep['종료코드']} {rep['실패'][:2]}"
    cmd_party.make(W, answers=GE.answers(truth))
    rep, code = cmd_equity.make(W, inp)
    out = D.jload(os.path.join(D.paths(W)['root'], '지분스캔.json'))
    return dict(out=out, rep=rep, code=code), truth, W, ''


def custom_spec():
    """세 종속기업 합성 입력에 지분 이벤트를 넣는다(기준일2 = 2025 회계연도)."""
    sp, _ = SR.gen(10, SYN_NOEV)
    sp = copy.deepcopy(sp)
    co = {r[0]: r for r in sp['회사']}
    for r in sp['회사']:
        r += [None] * (25 - len(r))
    ev = []

    def row(S, d, t, p0, p1, C, K, extra=None):
        x = [S, d, t, p0, p1, C, 'Y', K, None, None, None, None, ''] + [None] * 23
        for k, v in (extra or {}).items():
            x[k] = v
        return x
    ev.append(row('S1', '2025-04-01', '유상증자', 0.8, 0.75, 60_000_000, 100_000_000, {33: 0}))
    ev.append(row('S1', '2025-06-30', '무상증자', 0.75, 0.75, 0, 20_000_000))
    ev.append(row('S2', '2025-08-01', '지배력상실', 0.55, 0.3, 300_000_000, None, {26: '관계기업', 30: '관계기업투자'}))
    co['S2'][10], co['S2'][11], co['S2'][18] = '2025-08-01', 300_000_000, 0.3
    co['S3'][10], co['S3'][11], co['S3'][17] = '2025-11-30', 500_000_000, '청산'
    s4 = ['S4', 'S4', '종속', 'KRW', 0.2, 0.6, '종속기업투자', '2025-06-30', 90_000_000] + [None] * 16
    sp['회사'].insert(4, s4)
    sp['잔액'] += [['S4', '현금', '현금및현금성자산', '자산', 150_000_000, 180_000_000, 180_000_000],
                 ['S4', '자본금', '자본금', '자본-기타', 100_000_000, 100_000_000, 100_000_000],
                 ['S4', '이익잉여금', '이익잉여금', '자본-이익잉여금', 50_000_000, 50_000_000, 80_000_000],
                 ['S4', '매출', '매출', '수익', 0, 30_000_000, 30_000_000]]
    for r in sp['잔액']:
        if r[0] == 'S1' and r[1] == '현금':
            r[4:7] = [v + 50_000_000 for v in r[4:7]]
    sp['잔액'].append(['S1', '주식발행초과금', '주식발행초과금', '자본-기타', 50_000_000, 50_000_000, 50_000_000])
    sp['취득시 자본'] = (sp.get('취득시 자본') or []) + [['S4', '자본금', 100_000_000, ''], ['S4', '이익잉여금', 62_000_000, '']]
    sp['지분변동'] = ev
    return sp


def main():
    C = Check('test_ledger_equity')
    with tmpdir() as T0:
        # ------------------------------------------------ 가
        runs = 0
        for seed in (0, 1, 3, 4, 8, 13, 17, 21):
            sp, _ = SR.gen(seed, SYN)
            ev = sp.get('지분변동') or []
            if not ev:
                continue
            Y1 = int(str(sp['설정']['기준일1'])[:4])
            for K in sorted({int(str(e[1])[:4]) - Y1 + 1 for e in ev} | {1}):
                res, truth, W, err = pipeline(sp, os.path.join(T0, f'ga{seed}_{K}'), K=K, seed=seed)
                runs += 1
                C.true(f'가 seed {seed} K {K} parse 종료 코드 0', not err, err)
                if res:
                    bad = compare(res['out'], truth)
                    C.true(f'가 seed {seed} K {K} 정답 대조', not bad, '; '.join(bad[:4]))
                    C.true(f'가 seed {seed} K {K} 이벤트 행 수', len(res['out']['지분변동']) == len(truth['events']))
        C.true('가 실행 수', runs >= 10, str(runs))
        # ------------------------------------------------ 나
        sp = custom_spec()
        for fmt in ('A1', 'A1D', 'A2', 'B1', 'M'):
            fm = {'P': (fmt, 'D1'), 'S1': (['A1D', 'A2', 'B1', 'M', 'A1'][['A1', 'A1D', 'A2', 'B1', 'M'].index(fmt)], 'D2')}
            res, truth, W, err = pipeline(sp, os.path.join(T0, f'na_{fmt}'), K=2, seed=5, formats=fm)
            C.true(f'나 {fmt} parse 종료 코드 0', not err, err)
            if not res:
                continue
            out = res['out']
            bad = compare(out, truth)
            C.true(f'나 {fmt} 정답 대조', not bad, '; '.join(bad[:5]))
            C.true(f'나 {fmt} 정답 이벤트 3건(불균등 증자, 무상증자, 지배력 상실)', len(truth['events']) == 3, str(truth['events']))
            iss = next((x for x in out['지분변동'] if x['값'][2] == '유상증자'), None)
            C.true(f'나 {fmt} 불균등 증자: 대가 < 순자산 변동, 피투자회사 전표와 보유회사 전표 근거', iss and iss['값'][5] < iss['값'][7]
                   and len({re.split(r'[|:]', r)[0] for r in iss['근거']}) >= 2,
                   str(iss and iss['근거']))
            loss = next((x for x in out['지분변동'] if x['값'][2] == '지배력상실'), None)
            C.true(f'나 {fmt} 지배력 상실: 잔여지분 계정과 처분손익', loss and loss['값'][30] == '관계기업투자' and loss['값'][32] is not None
                   and loss['값'][32] == loss['값'][5] + loss['값'][31] + loss['값'][10], str(loss and loss['값'][:12]))
            s3 = [s['내용'] for s in out['징후'] if s['대상회사'] == 'S3']
            C.true(f'나 {fmt} 청산 전부 처분 징후', '투자주식 전액 감소' in s3 and '청산 관련 적요' in s3, str(s3))
            C.true(f'나 {fmt} 가지급금 청산 적요는 징후 아님', not any(s['내용'] == '청산 관련 적요' and s['대상회사'] in ('', 'P') for s in out['징후']))
            C.true(f'나 {fmt} 금융자산 매입은 후보 아님', not any('한빛' in str(s['이름']) for s in out['징후']))
            C.true(f'나 {fmt} 종료 코드 3(목록 밖 출자 여쭘)', res['code'] == 3)
            rec = {(x['보유회사'], x['대상회사']): x for x in out['명세대사']}
            diff = [k for k, x in rec.items() if x['명세기초'] is not None and x['명세기말'] is not None
                    and x['명세기초'] + x['분개증가'] - x['분개감소'] != x['명세기말']]
            C.true(f'나 {fmt} 투자주식 명세 대사 차이 0', not diff and len(rec) >= 4, f'{diff} {len(rec)}')
            if fmt == 'A1':
                W_A1, truth_A1, sp_A1 = W, truth, sp
        # ------------------------------------------------ 다
        res, truth, W, err = pipeline(sp, os.path.join(T0, 'da'), K=2, seed=5, statements=None, formats={'P': ('A1', 'D1')})
        if res:
            out = res['out']
            bad = compare(out, truth)
            C.true('다 명세 없음: 유형·금액 = 정답, 지분율은 공란 또는 정답', not bad, '; '.join(bad[:4]))
            C.true('다 명세 없음: 지분율 전후 공란', all(x['값'][3] is None or x['값'][2] in NOOP for x in out['지분변동'])
                   and any(x['값'][4] is None for x in out['지분변동']))
            qs = [q['문구'] for q in out['질문']]
            C.true('다 지분율을 여쭘', any('전과 후의 지배기업 지분율' in q for q in qs) and res['code'] == 3, str(qs[:3]))
            C.true('다 잔여 지분율을 여쭘', any('남은 지분율' in q for q in qs))
            s3 = next((x for x in out['회사'] if x['구분'] == '처분' and x['값'][0] == 'S3'), None)
            C.true('다 청산 적요로 전부 처분(잔여 0)', s3 is not None and s3['값'][18] == 0, str(s3 and s3['값'][18]))
            bq = [q for q in qs if any(re.search(p, q) for p in BAN)]
            C.true('다 여쭐 내용 금지 표현 0건', not bq, str(bq[:2]))
            C.true('다 여쭐 내용 존댓말', all(q.rstrip().endswith(('요?', '다.')) for q in qs), str([q for q in qs if not q.endswith(('요?', '다.'))][:2]))
        # ------------------------------------------------ 라
        res, truth, W, err = pipeline(sp, os.path.join(T0, 'ra'), K=2, seed=5, acq_tb=False, formats={'P': ('A1', 'D1')})
        if res:
            aq = {a['값'][1]: (a['값'][2], a['값'][3]) for a in res['out']['취득시자본'] if a['값'][0] == 'S4'}
            J, _ = D.load_std(W)
            d4 = dt.date(2025, 6, 30)
            ni = sum(ln.credit - ln.debit for ln in J.get('S4', []) if ln.date and ln.date <= d4 and ln.acct_norm == '매출')
            C.true('라 재구성: 자본금 = 기초', aq.get('자본금', (None,))[0] == 100_000_000, str(aq))
            C.true('라 재구성: 이익잉여금 = 기초 + 취득일까지 손익', aq.get('이익잉여금', (None,))[0] == 50_000_000 + ni and ni > 0, f'{aq} {ni}')
            C.true('라 재구성 근거 표시', all('재구성' in v[1] for v in aq.values()), str(aq))
            C.true('라 취득시 자본 근거가 다르면 정답(시산표)과 다를 수 있음을 비고로 남김', '취득일까지 손익' in aq.get('이익잉여금', (0, ''))[1])
        # ------------------------------------------------ 마
        for c in CASES:
            cd = os.path.join(SKILL, 'cases', c)
            if not os.path.isdir(cd):
                C.true(f'마 {c} 사례 있음', False)
                continue
            spc = G.spec_from_case(cd)
            dates = [k for k in range(1, 7) if spc['설정'].get(f'기준일{k}')]
            Ks = set()
            for e in spc.get('지분변동') or []:
                for k in dates:
                    _, s_, e_ = GE.period(spc, k)
                    if s_.isoformat() <= str(e[1])[:10] <= e_.isoformat():
                        Ks.add(k)
            for K in sorted(Ks):
                res, truth, W, err = pipeline(spc, os.path.join(T0, f'ma_{c}_{K}'), K=K, inp=os.path.join(cd, 'input'))
                C.true(f'마 {c} K {K} parse', not err, err)
                if res:
                    bad = compare(res['out'], truth)
                    C.true(f'마 {c} K {K} 정답 대조', not bad, '; '.join(bad[:4]))
                    C.true(f'마 {c} K {K} 입력 시트 같은 행 표시', all(x['이미있음'] for x in res['out']['지분변동']
                                                              if any(str(e[0]) == x['값'][0] and str(e[1])[:10] == x['값'][1] and e[2] == x['값'][2]
                                                                     for e in spc['지분변동'])))
        # ------------------------------------------------ 바
        pd = PartyDict.load(D.paths(W_A1)['party'])
        nm = Names(pd)
        n1 = truth_A1['names']['S1']
        C.true('바 이름 + 지분 낱말', nm.find(f'{n1}지분 추가 취득')[0] == 'S1')
        C.true('바 (주) 붙은 이름', nm.find(f'(주){n1} 유상증자 참여')[0] == 'S1')
        C.true('바 비슷한 이름은 다른 회사', nm.find(f'{n1}서비스 출자')[0] is None and nm.find(f'{n1}에너지 매입')[0] is None)
        C.true('바 두 회사가 걸리면 정하지 않음', nm.find(f"{n1} {truth_A1['names']['S2']} 주식 교환")[0] is None)
        C.true('바 청산 적요 판정', LIQ_STRONG.search('청산 잔여재산 분배') and LIQ_STRONG.search('법인 해산') and not LIQ_STRONG.search('가지급금 청산')
               and LIQ_WEAK.search('가지급금 청산'))
        sc = Scanner(W_A1)
        C.true('바 처분손익 계정 판정', sc.cat('P', '', '종속기업처분손익') == '투자주식처분이익' and sc.cat('P', '', '관계기업투자처분손실') == '투자주식처분손실'
               and sc.cat('P', '', '유형자산처분이익') == '유형자산처분이익')
        C.true('바 금융자산 계정', sc.cat('P', '', '기타포괄손익-공정가치측정금융자산') == '금융자산'
               and sc.cat('P', '', '기타포괄손익-공정가치측정금융자산평가손익') == '기타포괄손익누계액')
        C.true('바 조사', josa('베타정밀', '과', '와') == '베타정밀과' and josa('알파소재', '과', '와') == '알파소재와')
        # ------------------------------------------------ 사
        inp = os.path.join(T0, 'input')
        import consol_cases
        sp_in = copy.deepcopy(sp_A1)
        sp_in['지분변동'] = []
        sp_in['취득시 자본'] = [r for r in sp_in['취득시 자본'] if r[0] != 'S4']
        for r in sp_in['회사']:
            if r[0] == 'S4':
                r[7], r[8], r[5] = None, None, None
            if r[0] == 'S2':
                r[10], r[11], r[18] = None, 1, None          # 처분대가 1: 다른 값이면 바꾸지 않고 보고
            if r[0] == 'S3':
                r[10], r[11] = None, None
        consol_cases.materialize(sp_in, inp)
        rep, code = cmd_equity.make(W_A1, inp)
        x = rep['확인엑셀']
        wb = openpyxl.load_workbook(x)
        ws = wb['지분변동 초안']
        hd = [c.value for c in ws[1]]
        ci = {h: i + 1 for i, h in enumerate(hd)}
        target = None
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, ci['유형']).value == '유상증자':
                ws.cell(r, ci['확인']).value = 'O'
                target = ws.cell(r, ci['초안번호']).value
        wc = wb['회사 신규·처분']
        hc = {c.value: i + 1 for i, c in enumerate(wc[1])}
        for r in range(2, wc.max_row + 1):
            if wc.cell(r, hc['회사코드']).value in ('S4', 'S2', 'S3'):
                wc.cell(r, hc['확인']).value = 'O'
        wa = wb['취득시 자본']
        for r in range(2, wa.max_row + 1):
            wa.cell(r, 6).value = 'O'
        marked = os.path.join(T0, '확인_표시.xlsx')
        wb.save(marked)
        P = D.paths(W_A1)
        dr_ev = os.path.join(P['draft'], '지분변동.json')
        f00 = os.path.join(inp, '00_연결구조.xlsx')

        def sheet_rows(sh):
            w = openpyxl.load_workbook(f00, data_only=True)
            return [list(r) for i, r in enumerate(w[sh].iter_rows(values_only=True)) if i > 0 and r and r[0] not in (None, '')]
        before = sheet_rows('지분변동')
        r0 = subprocess.run([PY, CLI, 'apply', dr_ev, inp, '--marks', marked, '--sheet', '지분변동 초안'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('사 --yes 없으면 입력 그대로', r0.returncode == 0 and sheet_rows('지분변동') == before, r0.stderr[-300:])
        r1 = subprocess.run([PY, CLI, 'apply', dr_ev, inp, '--marks', marked, '--sheet', '지분변동 초안', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        rep1 = json.loads(r1.stdout) if r1.returncode == 0 else {}
        after = sheet_rows('지분변동')
        dj = D.jload(dr_ev)
        want = next(r['값'] for r in dj['행'] if r['번호'] == target)
        C.true('사 확인 표시 행만 옮김', rep1.get('옮긴행') == [target] and len(after) == len(before) + 1, str(rep1)[:300])
        got = after[-1]
        C.true('사 옮긴 값 = 초안', got[0] == want[0] and got[2] == want[2] and got[5] == want[5] and got[7] == want[7]
               and (got[1].date() if hasattr(got[1], 'date') else got[1]) == dt.date.fromisoformat(want[1]), f'{got[:8]} {want[:8]}')
        r2 = subprocess.run([PY, CLI, 'apply', dr_ev, inp, '--marks', marked, '--sheet', '지분변동 초안', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('사 두 번째는 같은 행 건너뜀', json.loads(r2.stdout).get('같은행건너뜀') == [target] and len(sheet_rows('지분변동')) == len(after))
        dr_co = os.path.join(P['draft'], '회사_신규처분.json')
        co_before = {r[0]: r for r in sheet_rows('회사')}
        r3 = subprocess.run([PY, CLI, 'apply', dr_co, inp, '--marks', marked, '--sheet', '회사 신규·처분', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        rep3 = json.loads(r3.stdout) if r3.returncode == 0 else {}
        co_after = {r[0]: r for r in sheet_rows('회사')}
        s4 = co_after.get('S4')
        C.true('사 회사 시트 행 수 그대로(빈 칸만 채움)', len(co_after) == len(co_before), f'{len(co_before)} {len(co_after)} {r3.stderr[-200:]}')
        C.true('사 신규 회사 취득일·취득대가 채움', s4 and s4[7] is not None and s4[7].date() == dt.date(2025, 6, 30) and s4[8] == 90_000_000, str(s4 and s4[:9]))
        C.true('사 신규 회사 이름 칸은 그대로', s4 and s4[1] == co_before['S4'][1])
        s2 = co_after.get('S2')
        C.true('사 처분일 채우고 다른 처분대가는 바꾸지 않음', s2 and s2[10] is not None and s2[11] == 1
               and any(d['번호'] and d['칸'].startswith('처분대가') for d in rep3.get('다른값', [])), str(rep3.get('다른값'))[:300])
        s3 = co_after.get('S3')
        C.true('사 전부 처분 처분일·처분대가 채움', s3 and s3[11] == 500_000_000)
        dr_aq = os.path.join(P['draft'], '취득시자본.json')
        aq_before = sheet_rows('취득시 자본')
        subprocess.run([PY, CLI, 'apply', dr_aq, inp, '--marks', marked, '--sheet', '취득시 자본', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        aq_after = sheet_rows('취득시 자본')
        C.true('사 취득시 자본 2줄 추가', len(aq_after) == len(aq_before) + 2 and {(r[0], r[1], r[2]) for r in aq_after[-2:]} ==
               {('S4', '자본금', 100_000_000), ('S4', '이익잉여금', 62_000_000)}, str(aq_after[-2:]))
        # ------------------------------------------------ 아
        r4 = subprocess.run([PY, CLI, 'equity', W_A1], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('아 CLI equity 종료 코드 3(여쭐 내용)', r4.returncode == 3, r4.stderr[-300:])
        h = subprocess.run([PY, CLI, '--help'], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('아 도움말에 equity', 'equity' in h.stdout)
        os.makedirs(os.path.join(T0, 'empty'), exist_ok=True)
        r5 = subprocess.run([PY, CLI, 'equity', os.path.join(T0, 'empty')], capture_output=True, text=True, encoding='utf-8', errors='replace')
        C.true('아 거래처 사전이 없으면 2', r5.returncode == 2)
        sp0, _ = SR.gen(10, SYN_NOEV)
        res, truth, W0, err = pipeline(sp0, os.path.join(T0, 'a0'), K=2, seed=2, noise=False)
        C.true('아 지분 변동 없는 해: 행 0, 종료 코드 0', res and not res['out']['지분변동'] and not res['out']['회사'] and res['code'] == 0,
               str(res and (res['out']['지분변동'][:2], res['out']['질문'][:2])))
        wb = openpyxl.load_workbook(os.path.join(D.paths(W_A1)['root'], '확인_지분변동.xlsx'))
        ws = wb['지분변동 초안']
        hd = [c.value for c in ws[1]]
        C.true('아 머리행 검은 바탕 흰 글씨', ws['A1'].fill.fgColor.rgb == 'FF000000' and ws['A1'].font.color.rgb == 'FFFFFFFF')
        C.true('아 금액 형식', ws.cell(2, hd.index('지배기업 대가') + 1).number_format == '#,##0;[Red](#,##0);-')
        C.true('아 확인 칸 키인 색', ws.cell(2, hd.index('확인') + 1).fill.fgColor.rgb == 'FFFFF2CC')
        C.true('아 날짜 형식', ws.cell(2, hd.index('이벤트일') + 1).number_format == 'yyyy-mm-dd')
        wr = wb['투자주식 대사']
        C.true('아 대사 시트 차이 행', wr.cell(wr.max_row, 1).value == '차이' and str(wr.cell(wr.max_row, 8).value).startswith('=SUM('))
        txt = [str(c.value) for w in wb for row in w.iter_rows() for c in row if isinstance(c.value, str) and not c.value.startswith('=')]
        C.true('아 엑셀 문구 금지 문자 0건', not [t for t in txt if re.search(r'[—→←⇒]|FAIL|누락|재요청|임의값', t)])
        C.true('아 엑셀 문서 속성 비움', not wb.properties.creator)
        history_tests(C, T0)
    return C.done()


# ---------------------------------------------------------------- 자 과거 이력 합성 원천(정답 = 생성기 사건 목록)
H_NAMES = {'P': '한울지주', 'S1': '가온소재', 'S2': '나린정밀', 'S3': '다올물산'}
H_EXT = ['서진상사', '한결물류', '보람전기']


def _hdate(r, y):
    return dt.date(y, r.randint(1, 12), r.randint(1, 28))


def build_history(out, seed=0, fmt='journal', ambiguous=False):
    """지배기업 P 와 종속기업 S1(설립), S2(외부 취득), S3(설립 뒤 당기 전부 처분)의 여러 연도 원천과 정답 이력.
    정답은 생성기가 직접 적은 사건 목록이다(스캔 엔진을 쓰지 않음)."""
    r = random.Random(seed * 17 + 3)
    os.makedirs(out, exist_ok=True)
    y0 = 2016 + r.randint(0, 3)
    V = {c: [] for c in ('P', 'S1', 'S3')}
    truth = []
    unit = lambda lo, hi: r.randint(lo, hi) * 1_000_000  # noqa: E731

    def nm(c):
        return r.choice([H_NAMES[c], f'㈜{H_NAMES[c]}', f'{H_NAMES[c]}(주)', f'주식회사 {H_NAMES[c]}'])

    def post(co, d, lines):
        assert sum(x[1] - x[2] for x in lines) == 0
        V[co].append((d, lines))
    inv, cash, gain = '종속기업투자', '보통예금', '종속기업투자처분이익'
    # 1 S1 설립 출자(S1 장부에 자본금 납입)
    d = _hdate(r, y0)
    a = unit(200, 600)
    post('P', d, [(inv, a, 0, nm('S1'), '설립 출자'), (cash, 0, a, None, '설립 출자 송금')])
    post('S1', d, [(cash, a, 0, None, '설립 자본금 납입'), ('자본금', 0, a, None, '설립 자본금 납입')])
    truth.append((d, 'S1', '설립 출자', a))
    # 2 S2 외부 주주에게서 취득(거래처는 매도인, 적요에 회사 이름)
    d = _hdate(r, y0 + 1)
    a = unit(300, 900)
    seller = r.choice(H_EXT)
    post('P', d, [(inv, a, 0, seller, f'{H_NAMES["S2"]} 주식 취득'), (cash, 0, a, seller, '주식 양수 대금')])
    truth.append((d, 'S2', '취득', a))
    # 3 S1 유상증자(지배기업 참여, 피투자회사 전표는 며칠 뒤)
    d = _hdate(r, y0 + 2)
    a = unit(50, 150) * 2
    post('P', d, [(inv, a, 0, nm('S1'), '증자 참여'), (cash, 0, a, None, '주금 납입')])
    d2 = d + dt.timedelta(days=r.randint(0, 9))
    post('S1', d2, [(cash, a, 0, None, '신주 발행'), ('자본금', 0, a // 2, None, '신주 발행'), ('주식발행초과금', 0, a // 2, None, '신주 발행')])
    truth.append((d, 'S1', '유상증자', a))
    # 4 S3 설립 출자(적요에 설립 낱말 없음, 피투자회사 납입 전표와 짝)
    d = _hdate(r, y0 + 2)
    a3 = unit(80, 160)
    post('P', d, [(inv, a3, 0, nm('S3'), '출자'), (cash, 0, a3, None, '출자금 송금')])
    if not ambiguous:
        post('S3', d, [(cash, a3, 0, None, '자본금 납입'), ('자본금', 0, a3, None, '자본금 납입')])
    else:
        # 다른 주주가 먼저 세운 회사에 신주 인수로 들어감: 설립인지 인수인지 장부만으로는 애매해 여쭌다
        d0 = d - dt.timedelta(days=300)
        post('S3', d0, [(cash, 50_000_000, 0, None, '자본금 납입'), ('자본금', 0, 50_000_000, None, '자본금 납입')])
        post('S3', d, [(cash, a3, 0, None, '신주 발행'), ('자본금', 0, a3, None, '신주 발행')])
        truth.append((d0, 'S3', '유상증자(지배기업 미참여)', 0))
    truth.append((d, 'S3', '설립 출자' if not ambiguous else '취득', a3))
    # 5 S2 추가취득
    d = _hdate(r, y0 + 3)
    a = unit(40, 120)
    seller = r.choice(H_EXT)
    post('P', d, [(inv, a, 0, seller, f'{H_NAMES["S2"]} 지분 추가 취득'), (cash, 0, a, seller, '주식 양수 대금')])
    truth.append((d, 'S2', '추가취득', a))
    # 6 S1 무상증자(피투자회사 장부만)
    d = _hdate(r, y0 + 4)
    a = unit(20, 60)
    post('S1', d, [('주식발행초과금', a, 0, None, '무상증자'), ('자본금', 0, a, None, '무상증자')])
    truth.append((d, 'S1', '무상증자', 0))
    # 7 S2 일부처분(처분이익)
    d = _hdate(r, 2025)
    b = unit(30, 90)
    g = unit(1, 20)
    post('P', d, [(cash, b + g, 0, H_EXT[0], '주식 매각 대금'), (inv, 0, b, nm('S2'), '지분 일부 매각'), (gain, 0, g, None, '처분이익')])
    truth.append((d, 'S2', '일부처분', -b))
    # 8 S3 당기 전부 처분
    d = _hdate(r, 2026)
    post('P', d, [(cash, a3, 0, H_EXT[1], '매각 대금'), (inv, 0, a3, nm('S3'), f'{H_NAMES["S3"]} 주식 전부 매각')])
    truth.append((d, 'S3', '전부 처분', -a3))
    # 잡음: 해마다 매출, 외부 회사 금융자산 매입(연결회사 아님)
    for y in range(y0, 2027):
        for co in ('P', 'S1'):
            m = unit(10, 50)
            post(co, _hdate(r, y), [('외상매출금', m, 0, r.choice(H_EXT), '상품 판매'), ('상품매출', 0, m, r.choice(H_EXT), '상품 판매')])
    post('P', _hdate(r, y0 + 3), [('기타포괄손익-공정가치측정금융자산', 25_000_000, 0, H_EXT[2], '주식 매입'), (cash, 0, 25_000_000, H_EXT[2], '주식 매입')])
    files = []
    for co, vs in V.items():
        vs.sort(key=lambda x: x[0])
        p = os.path.join(out, f'{co}_{"계정별원장" if (fmt == "ledger" and co == "P") else "분개장"}.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        if fmt == 'ledger' and co == 'P':
            ws.title = '계정별원장'
            ws.append(['계정코드', '계정명', '날짜', '적요', '거래처명', '차변', '대변', '잔액'])
            bal = 0
            for d, lines in vs:
                for a_, dr, cr, pn, memo in lines:
                    if a_ != inv:
                        continue
                    bal += dr - cr
                    ws.append(['18100', a_, d.strftime('%Y/%m/%d'), memo, pn, dr or None, cr or None, bal])
            kind = '계정별원장'
        else:
            ws.title = '분개장'
            ws.append(['전표일자', '전표번호', '계정과목', '차변', '대변', '거래처명', '적요'])
            for i, (d, lines) in enumerate(vs, 1):
                for a_, dr, cr, pn, memo in lines:
                    ws.append([dt.datetime(d.year, d.month, d.day), f'{d.year}-{i:05d}', a_, dr or None, cr or None, pn, memo])
            kind = '분개장'
        wb.save(p)
        files.append(dict(번호=len(files) + 1, 회사=co, 종류=kind, 파일=p))
    mp = os.path.join(out, '스캔대상목록.json')
    with open(mp, 'w', encoding='utf-8') as fh:
        json.dump({'기준일': '2026-12-31', '시작일': '2026-01-01', '자료': files}, fh, ensure_ascii=False, indent=1)
    truth.sort(key=lambda x: (x[1], x[0]))
    exp = []
    run = defaultdict(int)
    for d, tgt, typ, amt in truth:
        run[tgt] += amt
        exp.append(dict(일자=d.isoformat(), 대상회사=tgt, 유형=typ, 변동=amt, 누계=run[tgt], 구간='개시일 전' if d < dt.date(2026, 1, 1) else '당기'))
    return mp, exp


H_ANSWERS = {'Q06': {'지배기업': {'코드': 'P', '회사명': H_NAMES['P']},
                     '종속기업': [{'코드': c, '회사명': H_NAMES[c]} for c in ('S1', 'S2', 'S3')]}}


def history_tests(C, T0):
    for seed in (0, 1, 2, 5):
        for fmt in ('journal', 'ledger'):
            T = os.path.join(T0, f'hist_{seed}_{fmt}')
            mp, exp = build_history(os.path.join(T, 'src'), seed, fmt)
            W = os.path.join(T, 'work')
            rep = scan(mp, W)
            C.true(f'자 {seed} {fmt} parse 종료 코드 0', rep['종료코드'] == 0, str(rep.get('실패'))[:300])
            cmd_party.make(W, answers=H_ANSWERS)
            out, code = cmd_equity.make_history(W)
            H = D.jload(os.path.join(D.paths(W)['root'], '지분이력.json'))
            got = [dict(일자=x['일자'], 대상회사=x['대상회사'], 유형=x['유형'], 변동=x['변동'], 누계=x['누계'], 구간=x['구간']) for x in H['이력']]
            if fmt == 'ledger':
                C.true(f'자 {seed} 투자주식 원장만이면 지배기업 단독 거래 대가 확인 표시',
                       all('대가 확인' in x['비고'] for x in H['이력'] if x['유형'] in ('취득', '추가취득', '일부처분', '전부 처분')))
            diff = [x for x in exp if x not in got] + [x for x in got if x not in exp]
            C.true(f'자 {seed} {fmt} 이력 = 정답', not diff, str(diff[:3]))
            C.true(f'자 {seed} {fmt} 종료 코드 0(여쭐 내용 없음)', code == 0 and not H['질문'], str(H['질문'][:2]))
            C.true(f'자 {seed} {fmt} 개시일 전 행 수', out['개시일전'] == sum(1 for x in exp if x['구간'] == '개시일 전'), str(out))
            C.true(f'자 {seed} {fmt} 금융자산 잡음 제외', not [x for x in H['이력'] if x['대상회사'] not in ('S1', 'S2', 'S3')])
            if seed == 0 and fmt == 'journal':
                s1 = [x for x in H['이력'] if x['대상회사'] == 'S1' and x['유형'] == '유상증자']
                C.true('자 유상증자는 지배기업 전표와 피투자회사 전표 근거', s1 and len({re.split(r'[|:]', g)[0] for g in s1[0]['근거']}) >= 2,
                       str(s1 and s1[0]['근거']))
                C.true('자 일부처분 처분손익 비고', any(x['유형'] == '일부처분' and '처분손익' in x['비고'] for x in H['이력']))
                wb = openpyxl.load_workbook(out['확인엑셀'])
                ws = wb['지분 변동 이력']
                hd = [c.value for c in ws[1]]
                C.true('자 엑셀 머리행 검은 바탕', ws['A1'].fill.fgColor.rgb == 'FF000000' and ws['A1'].font.color.rgb == 'FFFFFFFF')
                C.true('자 엑셀 날짜·금액 형식', ws.cell(2, 1).number_format == 'yyyy-mm-dd'
                       and ws.cell(2, hd.index('투자주식 누계') + 1).number_format == '#,##0;[Red](#,##0);-')
                C.true('자 엑셀 회사 표시 회사명(코드)', ws.cell(2, 3).value in [f'{H_NAMES[c]}({c})' for c in ('S1', 'S2', 'S3')], str(ws.cell(2, 3).value))
                txt = [str(c.value) for w in wb for row in w.iter_rows() for c in row if isinstance(c.value, str)]
                C.true('자 엑셀 문구 금지 표현 0건', not [x for x in txt if any(re.search(b, x) for b in BAN[:9])], '')
    # 설립인지 애매한 취득(다른 주주가 먼저 세운 회사의 신주 인수)은 정답 '취득'이고 설립인지 여쭘(종료 코드 3)
    T = os.path.join(T0, 'hist_amb')
    mp, exp = build_history(os.path.join(T, 'src'), 3, 'journal', ambiguous=True)
    W = os.path.join(T, 'work')
    scan(mp, W)
    cmd_party.make(W, answers=H_ANSWERS)
    out, code = cmd_equity.make_history(W)
    H = D.jload(os.path.join(D.paths(W)['root'], '지분이력.json'))
    got = [dict(일자=x['일자'], 대상회사=x['대상회사'], 유형=x['유형'], 변동=x['변동'], 누계=x['누계'], 구간=x['구간']) for x in H['이력']]
    diff = [x for x in exp if x not in got] + [x for x in got if x not in exp]
    C.true('자 애매한 취득 이력 = 정답(먼저 세운 다른 주주 납입 포함)', not diff, str(diff[:3]))
    C.true('자 애매한 취득은 설립인지 여쭘(종료 코드 3)', code == 3 and any('설립 때 출자인지' in q['문구'] and '다올물산(S3)' in q['문구']
                                                           for q in H['질문']), str(H['질문']))
    r = subprocess.run([PY, CLI, 'equity', W, '--history'], capture_output=True, text=True, encoding='utf-8', errors='replace')
    C.true('자 CLI equity --history 종료 코드 3', r.returncode == 3, r.stdout[-300:] + r.stderr[-300:])
    os.makedirs(os.path.join(T0, 'hist_empty'), exist_ok=True)
    r = subprocess.run([PY, CLI, 'equity', os.path.join(T0, 'hist_empty'), '--history'], capture_output=True, text=True, encoding='utf-8', errors='replace')
    C.true('자 CLI --history 거래처 사전이 없으면 2', r.returncode == 2)
    C.true('자 CLI 출력에 경로·영문 판정 없음', not re.search(r'[/\\][^ ]+[/\\]|FAIL|PASS', r.stdout), r.stdout[-300:])
    qs = [q['문구'] for q in H['질문']]
    C.true('자 여쭐 내용 존댓말·금지 표현 0건', all(q.endswith('요?') and not any(re.search(b, q) for b in BAN) for q in qs), str(qs))


if __name__ == '__main__':
    sys.exit(main())
