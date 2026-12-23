# -*- coding: utf-8 -*-
"""원천 스캔 5단계(빈출): 기말 내부재고 미실현, 내부 유형·무형자산 매매, 내부 채권 대손충당금. 사용자 문구 전수 검사.

합성 원천(_ledger_synth_unreal.build_un)을 parse, party, accounts 로 읽은 뒤 unreal 을 돌려 정답과 맞춘다.
  가 synth_random seed 여러 개(거래처 칸이 있는 형식 A1·A1D·B1): 미실현_재고·미실현_유형자산·내부충당금 초안 = 정답, 전기 내부 매매의 외부 처분일,
     잡음(외부 매입 재고, 비슷한 이름 매입처, 기초에만 있는 내부 재고, 같은 날 여러 자산 매각, 비슷한 이름·외부 회사에 매각, 외부 충당금)은 초안 밖,
     자체 검증 통과, 이익률 답을 주면 종료 코드 0
  나 기본 형식 순환(A1, A1D, A2, B1, M): 적요에만 상대가 있는 장부도 같은 정답
  다 명세 없음, 답 없음: 기말 잔량·이익률·내용연수(토지 빼고)·기초 충당금 여쭘(종료 코드 3), 답(JSON, 확인용 엑셀 답 칸)을 주면 정답, 내용연수 월 단위 명세
  라 이익률 참고값(판매회사 시산표)은 문구에만 있고 초안 값은 답 전까지 비어 있음
  마 확인용 엑셀 하우스 스타일, apply(확인 O 행만, 외부 처분일은 같은 거래번호 행 빈 칸 채움)
  바 CLI unreal 종료 코드(거래처 사전 없음 2, 여쭐 내용 3, 답 0), 도움말, 출력에 경로·영문 판정 없음
  사 기존 사례 입력에서 만든 원천: 미실현 재고·유형자산 초안 = 정답
  아 사용자 문구 전수 검사: parse·party·accounts·ic·equity·unreal 의 여쭐 내용 JSON 과 확인용 엑셀 사용자 열 전체에 금지 표현·형식 없음
"""
import datetime as dt
import glob
import json
import os
import re
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)
sys.path.insert(0, HERE)
sys.path.insert(0, SCRIPTS)

import openpyxl  # noqa: E402

from _util import tmpdir, Check  # noqa: E402
import _ledger_synth as G  # noqa: E402
import _ledger_synth_unreal as GU  # noqa: E402
import _ledger_synth_equity as GE  # noqa: E402
import synth_random as SR  # noqa: E402
import consol_cases  # noqa: E402
import consol_io  # noqa: E402
from ledger import draft as D, cmd_party, cmd_accounts, cmd_ic, cmd_equity, cmd_unreal  # noqa: E402
from ledger.cmd_parse import scan  # noqa: E402
from ledger.unreal import INV_HEAD, PPE_HEAD, ALLOW_HEAD  # noqa: E402
from ledger.xlsx import FONT, NUM  # noqa: E402

PY = sys.executable
CLI = os.path.join(SCRIPTS, 'consol_ledger.py')
SYN = dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=False, div=True, ic_inv=True, ic_ppe=True, events=False, multi=False, assoc=False,
                                       pref=False, cc=False))
FULL = ['A1', 'A1D', 'B1']
SEEDS = (3, 5, 7, 11, 19, 23)
# 사용자 문구 금지 표현: 누락·재요청·임의값, 영문 판정, 검증 코드, 파일 경로·확장자, 영문 키(밑줄), em-dash·화살표, 설명투, 옛 어미, 이모지
BAN = [r'누락', r'재요청', r'임의값', r'FAIL', r'PASS', r'\bINFO\b', r'REVIEW', r'(?<![A-Za-z0-9])[LV]\d{2}(?!\d)', r'경로', r'\.xlsx', r'\.json', r'\.csv',
       r'[A-Za-z]+_[A-Za-z_]+', r'[—–→←⇒]', r'이어야 함', r'오류 코드', r'주시겠습니까', r'[\U0001F300-\U0001FAFF☀-➿]', r'00:00:00',
       r'명령을', r'\bparse\b|\bparty\b|\bequity\b|\bunreal\b|\bapply\b']
SKIP_COLS = ('근거 전표', '키', '전표', '짝 전표', '짝', '근거', '정규화명', '거래처코드', '계정코드', '초안번호', '사업자번호', '명세 행', '원천 머리글',
             '거래처명', '다른 이름', '계정명', '계정', '계정과목', '거래처', '매입처', '품목', '사전 낱말', '이름', '상대 후보', '시트', '열', '원천', 'CF 항목',
             '자산', '적요', '재고 계정', '매출원가 계정', '충당금 계정', '대손상각비 계정', '자산 계정', '감가상각누계액 계정', '감가상각비 계정',
             '처분이익 계정', '처분손익 계정', '투자주식 계정', '채권 계정', '채무 계정', '수익 계정', '비용 계정', '계정명 ', '출처', '거래번호')


def pipeline(sp, T, seed=0, answers=True, run_ic=False, **kw):
    mp, truth = GU.build_un(sp, os.path.join(T, 'src'), seed=seed, **kw)
    W = os.path.join(T, 'work')
    rp = scan(mp, W)
    cmd_party.make(W, answers=GU.answers(truth))
    cmd_accounts.make(W)
    inp = os.path.join(T, 'input')
    consol_cases.materialize(truth['spec'], inp)
    if run_ic:
        cmd_ic.make(W, inp)
    rep, err, code = cmd_unreal.make(W, inp, GU.margins(truth) if answers is True else answers)
    return dict(truth=truth, W=W, inp=inp, parse=rp['종료코드'], rep=rep, err=err, code=code, mp=mp)


def add_cash(sp):
    """현금 계정이 없는 회사에 0 원 현금 계정을 더한다(생성기가 다른 계정을 현금 대용으로 쓰지 않게, test_ledger_ic 와 같음)."""
    sp = json.loads(json.dumps(sp))
    rows = sp.get('잔액') or []
    for c in list(dict.fromkeys(r[0] for r in rows)):
        if not any(r[0] == c and str(r[1]) in ('현금', '보통예금') for r in rows):
            n = max(len(r) for r in rows if r[0] == c)
            rows.append([c, '현금', '현금및현금성자산', '자산'] + [0] * (n - 4))
    return sp


def drafts(W):
    return {n: D.jload(os.path.join(D.paths(W)['draft'], f'{n}.json')) for n in ('미실현_재고', '미실현_유형자산', '내부충당금')}


def scan_json(W):
    return D.jload(os.path.join(D.paths(W)['root'], '미실현스캔.json'))


def compare(truth, W, ppe_accts=True, allow=True):
    """초안과 정답 대조. 반환 문제 목록."""
    dl = drafts(W)
    probs = []
    inv = sorted((r['값'][1], r['값'][2], r['값'][3], r['값'][4]) for r in (dl['미실현_재고'] or {}).get('행', []))
    want = sorted((t['판매'], t['매입'], t['금액'], t['이익률']) for t in truth['inv'])
    if inv != want:
        probs.append(('미실현_재고', inv[:4], want[:4]))
    prs = [r['값'] for r in (dl['미실현_유형자산'] or {}).get('행', []) if r['값'][0] != 'TPREV']
    gp = sorted((v[1], v[2], v[3], v[4], v[5], v[6] or 0) + ((v[7], v[10]) if ppe_accts else ()) for v in prs)
    wp = sorted((t['일자'], t['판매'], t['매입'], t['대금'], t['장부'], t['내용연수']) + ((t['자산계정'], t['손익계정']) if ppe_accts else ())
                for t in truth['ppe'])
    if gp != wp:
        probs.append(('미실현_유형자산', sorted(set(gp) - set(wp))[:3], sorted(set(wp) - set(gp))[:3]))
    nondep = {(t['일자'], t['대금']) for t in truth['ppe'] if t['비상각']}
    bad_dep = [v for v in prs if (v[1], v[4]) in nondep and (v[8] or v[9])]
    if bad_dep:
        probs.append(('비상각 자산 상각 계정', bad_dep[:2]))
    ext = {r['값'][0]: r['값'][12] for r in (dl['미실현_유형자산'] or {}).get('행', []) if r['값'][0] == 'TPREV'}
    wext = {t['거래번호']: t['처분일'] for t in truth['ext']}
    if ext != wext:
        probs.append(('외부 처분일', ext, wext))
    if allow:
        ga = sorted(tuple(r['값'][1:7]) for r in (dl['내부충당금'] or {}).get('행', []))
        wa = sorted((t['채권'], t['채무'], t['계정'], t['기말'], t['기초'], t['비용계정']) for t in truth['allow'])
        if ga != wa:
            probs.append(('내부충당금', ga, wa))
    return probs


def user_texts(W):
    """사용자에게 보이는 문구: 여쭐 내용 JSON 의 문구·머리·끝, 확인용 엑셀의 머리행과 사용자 열 글자 칸. 반환 [(출처, 글)]."""
    root = D.paths(W)['root']
    out = []
    qs = D.jload(os.path.join(root, '여쭐질문.json'), []) or []
    for q in qs:
        out += [('여쭐질문', q.get('머리', '')), ('여쭐질문', q.get('끝', ''))] + [('여쭐질문', it['문구']) for it in q.get('항목', [])]
    for f, k in (('여쭐질문_내부거래.json', None), ('지분스캔.json', '질문'), ('미실현스캔.json', '질문')):
        d = D.jload(os.path.join(root, f))
        for q in ((d or {}).get(k) if k else d) or []:
            out.append((f, q['문구']))
    for f in sorted(glob.glob(os.path.join(root, '확인_*.xlsx'))):
        wb = openpyxl.load_workbook(f)
        for ws in wb.worksheets:
            head = [c.value for c in ws[1]]
            for row in ws.iter_rows(min_row=1):
                for j, c in enumerate(row):
                    v = c.value
                    if isinstance(v, str) and not v.startswith('=') and (c.row == 1 or (j < len(head) and head[j] not in SKIP_COLS)):
                        out.append((f'{os.path.basename(f)}:{ws.title}', v))
    return out


def date_cells(W):
    """확인용 엑셀 날짜 칸 중 시각이 보이거나 yyyy-mm-dd 형식이 아닌 칸."""
    bad = []
    for f in sorted(glob.glob(os.path.join(D.paths(W)['root'], '확인_*.xlsx'))):
        wb = openpyxl.load_workbook(f)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, (dt.date, dt.datetime)):
                        if c.number_format != 'yyyy-mm-dd' or (isinstance(c.value, dt.datetime) and c.value.time() != dt.time(0)):
                            bad.append(f'{os.path.basename(f)}:{ws.title}!{c.coordinate} {c.number_format}')
    return bad


def question_form(W, names):
    """여쭐 내용 형식: 정중한 끝맺음, 회사 표시 회사명(코드), 날짜 yyyy-mm-dd, 금액 천단위 콤마. 반환 위반 목록."""
    bad = []
    for src, q in user_texts(W):
        if not src.startswith(('여쭐', '지분스캔', '미실현스캔')):
            continue
        if not q or src == '여쭐질문' and not q.endswith(('요?', '다.', '요.')):
            if q and not q.endswith(('요?', '다.', '요.')):
                bad.append(('끝맺음', q))
            continue
        if src != '여쭐질문' and not q.rstrip().endswith(('요?', '다.', '요.')):
            bad.append(('끝맺음', q))
        for code, nm in names.items():
            for m in re.finditer(rf'(?<![\w(]){re.escape(code)}(?![\w)])', q):
                bad.append(('회사 표시', code, q))
                break
            if nm and nm in q and not re.search(rf'{re.escape(nm)}\({re.escape(code)}\)', q) and not re.search(rf'{re.escape(nm)}[가-힣]', q):
                bad.append(('회사명(코드) 아님', nm, q))
        s = re.sub(r'\d{4}-\d{2}-\d{2}', '', q)
        s = re.sub(r'전표 [^,)]+', '', s)
        if re.search(r'(?<![\d,.])\d{4,}(?![\d,])', s):
            bad.append(('금액 콤마', q))
        if re.search(r'\d{4}[./]\d{1,2}[./]\d{1,2}', q):
            bad.append(('날짜 형식', q))
    return bad


def banned(texts):
    return [(s, t) for s, t in texts if any(re.search(b, t) for b in BAN)]


def main():
    C = Check('test_ledger_unreal')
    sch = consol_io.SCHEMA['02'][1]
    C.true('초안 머리 = 입력 양식 02 미실현_재고·미실현_유형자산·내부충당금(SKILL.md 2절 칸 규약)',
           INV_HEAD == sch['미실현_재고'] and PPE_HEAD == sch['미실현_유형자산'] and ALLOW_HEAD == sch['내부충당금'])
    with tmpdir() as T0:
        # ------------------------------------------------ 가 synth seeds(거래처 칸 있는 형식)
        n_ok = 0
        first = None
        for seed in SEEDS:
            sp, _ = SR.gen(seed, SYN)
            cos = [r[0] for r in sp['회사'] if r[2] in ('지배', '종속')]
            fm = {c: (FULL[i % 3], 'D1' if i % 2 == 0 else 'D2') for i, c in enumerate(cos)}
            R = pipeline(sp, os.path.join(T0, f'ga{seed}'), seed=seed, formats=fm)
            first = first or R
            tr = R['truth']
            pr = compare(tr, R['W'])
            ok = R['parse'] == 0 and R['code'] == 0 and not pr
            n_ok += ok
            C.true(f'가 seed {seed} 초안 = 정답(재고 {len(tr["inv"])}, 자산 {len(tr["ppe"])}, 외부 처분 {len(tr["ext"])}, 충당금 {len(tr["allow"])})', ok,
                   f"parse {R['parse']} code {R['code']} {pr}")
        R = first
        sj = scan_json(R['W'])
        C.true('가 자체 검증 모두 통과', all(g['결과'] == 'PASS' for g in sj['검증']), str(sj['검증']))
        C.true('가 여섯 시드 모두 정답', n_ok == len(SEEDS))
        judge = {r['판정'] for r in sj['재고명세']}
        C.true('가 재고 명세 잡음 판정(외부 매입, 비슷한 이름, 기초에만 있음)',
               '외부 매입' in judge and any('이름이 비슷한' in j for j in judge) and any('기초에만' in j for j in judge), str(judge))
        C.true('가 비슷한 이름·외부 매입 재고는 초안에 없음', all(r['판매회사'] for r in sj['재고명세'] if r['판정'] == '내부 매입, 기말 재고 반영'))
        dl = drafts(R['W'])
        same_day = [r for r in dl['미실현_유형자산']['행'] if r['값'][7] in ('기계장치', '비품')]
        C.true('가 같은 날 두 자산 매각은 두 행(금액별로 짝)', len(same_day) == 2 and len({r['값'][1] for r in same_day}) == 1, str([r['값'][:6] for r in same_day]))
        land = [r for r in dl['미실현_유형자산']['행'] if r['값'][7] == '토지']
        C.true('가 토지는 내용연수 0, 상각 계정 공란', land and land[0]['값'][6] == 0 and land[0]['값'][8] is None and land[0]['값'][9] is None)
        sw = [r for r in dl['미실현_유형자산']['행'] if r['값'][7] == '소프트웨어']
        C.true('가 처분손실 자산은 손상 징후 확인 비고', sw and '손상 징후' in sw[0]['비고'])
        C.true('가 상각 시작일이 거래일과 다르면 비고', any('상각 시작일' in r['비고'] for r in same_day))
        C.true('가 외부 매각(비슷한 이름, 외부 회사)은 초안에 없음', len(dl['미실현_유형자산']['행']) == len(R['truth']['ppe']) + len(R['truth']['ext']))
        C.true('가 초안 머리 = 02 미실현_재고·미실현_유형자산·내부충당금 양식',
               dl['미실현_재고']['머리'] == INV_HEAD and dl['미실현_유형자산']['머리'] == PPE_HEAD and dl['내부충당금']['머리'] == ALLOW_HEAD)
        C.true('가 초안은 확인 false', all(not r['확인'] for d in dl.values() for r in d['행']))
        C.true('가 미실현_유형자산 초안 채움키 1', dl['미실현_유형자산'].get('채움키') == 1)
        # ------------------------------------------------ 나 기본 형식 순환
        for seed in (7, 23):
            sp, _ = SR.gen(seed, SYN)
            R2 = pipeline(sp, os.path.join(T0, f'na{seed}'), seed=seed)
            pr = compare(R2['truth'], R2['W'])
            C.true(f'나 seed {seed} 형식 순환(채움형·적요 거래처 포함) 초안 = 정답', R2['parse'] == 0 and R2['code'] == 0 and not pr,
                   f"{R2['parse']} {R2['code']} {pr} {R2['truth']['base']['formats']}")
        # ------------------------------------------------ 다 명세 없음, 답 없음
        sp, _ = SR.gen(7, SYN)
        cos = [r[0] for r in sp['회사'] if r[2] in ('지배', '종속')]
        fm = {c: (FULL[i % 3], 'D1' if i % 2 == 0 else 'D2') for i, c in enumerate(cos)}
        R3 = pipeline(sp, os.path.join(T0, 'da'), seed=7, formats=fm, schedules=False, answers=None)
        qs = scan_json(R3['W'])['질문']
        keys = [q['키'] for q in qs]
        tr3 = R3['truth']
        C.true('다 여쭐 내용이 남아 종료 코드 3', R3['code'] == 3, str(R3['code']))
        C.true('다 기말 잔량을 여쭘(매입처별 명세 없음)', all(f"재고|{t['판매']}|{t['매입']}" in keys for t in tr3['inv']), str(keys))
        C.true('다 이익률을 함께 여쭘', all(f"이익률|{t['판매']}|{t['매입']}" in keys for t in tr3['inv']))
        nland = [t for t in tr3['ppe'] if not t['비상각'] and t['내용연수']]
        C.true('다 내용연수를 여쭘(토지 빼고)', sum(1 for k in keys if k.startswith('내용연수|')) == len(nland), str(keys))
        C.true('다 답 전 초안 내용연수 공란, 토지 0', all((r['값'][6] is None) != (r['값'][7] == '토지') for r in drafts(R3['W'])['미실현_유형자산']['행']
                                                         if r['값'][0] != 'TPREV' and r['값'][7] in dict(GU.NEW_ASSETS)))
        lifeq = {q['키']: q for q in qs if q['키'].startswith('내용연수|')}
        ans = dict(GU.margins(tr3))
        ans.update({f"재고|{t['판매']}|{t['매입']}": t['금액'] for t in tr3['inv']})
        for r in drafts(R3['W'])['미실현_유형자산']['행']:
            k = f"내용연수|{r['값'][0]}"
            if k in lifeq:
                t = next(t for t in tr3['ppe'] if t['일자'] == r['값'][1] and t['대금'] == r['값'][4])
                ans[k] = t['내용연수']
        for t in tr3['allow']:
            ans[f"기초충당금|{t['채권']}|{t['채무']}"] = t['기초']
        # 확인용 엑셀 답 칸으로 일부, JSON 으로 나머지
        xp = os.path.join(D.paths(R3['W'])['root'], '확인_미실현.xlsx')
        wb = openpyxl.load_workbook(xp)
        ws = wb['여쭐 내용']
        hd = [c.value for c in ws[1]]
        half = {}
        for row in ws.iter_rows(min_row=2):
            k = row[hd.index('키')].value
            if k in ans and k.startswith('이익률|'):
                v = ans[k]
                row[hd.index('답')].value = f'{v * 100:g}%'
                half[k] = v
        mk = os.path.join(T0, 'da_marks.xlsx')
        wb.save(mk)
        rest = {k: v for k, v in ans.items() if k not in half}
        rep, err, code = cmd_unreal.make(R3['W'], R3['inp'], rest, mk)
        pr = compare(tr3, R3['W'], allow=False)
        C.true('다 답(엑셀 답 칸 이익률 %, JSON 나머지)을 주면 종료 코드 0, 초안 = 정답', code == 0 and not pr, f'{code} {pr} {scan_json(R3["W"])["질문"][:2]}')
        al = drafts(R3['W'])['내부충당금']['행']
        C.true('다 충당금 명세가 없어도 전표 거래처로 기말 = 기초(답) + 증감', sorted(tuple(r['값'][1:6]) for r in al) ==
               sorted((t['채권'], t['채무'], t['계정'], t['기말'], t['기초']) for t in tr3['allow']), str([r['값'] for r in al]))
        C.true('다 답변은 저장되어 다음 실행에도 쓰임', cmd_unreal.make(R3['W'], R3['inp'])[2] == 0)
        R4 = pipeline(SR.gen(5, SYN)[0], os.path.join(T0, 'da_m'), seed=5, life_unit='월',
                      formats={c: (FULL[i % 3], 'D1') for i, c in enumerate([r[0] for r in SR.gen(5, SYN)[0]['회사'] if r[2] in ('지배', '종속')])})
        C.true('다 내용연수 월 단위 명세도 정답', R4['code'] == 0 and not compare(R4['truth'], R4['W']), str(compare(R4['truth'], R4['W'])))
        # ------------------------------------------------ 라 이익률 참고값
        mq = [q for q in qs if q['키'].startswith('이익률|')]
        C.true('라 이익률 질문에 판매회사 시산표 참고값(%)', mq and all('시산표 기준 매출총이익률' in q['문구'] and '%' in q['문구'] for q in mq),
               str([q['문구'] for q in mq][:1]))
        R5 = pipeline(sp, os.path.join(T0, 'ra'), seed=7, formats=fm, answers=None)
        inv5 = drafts(R5['W'])['미실현_재고']['행']
        C.true('라 답 전 초안 이익률 공란(참고값을 확정값으로 쓰지 않음)', inv5 and all(r['값'][4] is None for r in inv5))
        basis = scan_json(R5['W'])['재고근거']
        C.true('라 산정 근거에 참고 이익률 = (매출 - 매출원가) / 매출', all(b['참고이익률'] is None or abs(b['참고이익률'] - (b['매출'] - b['매출원가']) / b['매출']) < 1e-3
                                                             for b in basis) and any(b['참고이익률'] is not None for b in basis))
        # ------------------------------------------------ 마 엑셀·apply
        xp = os.path.join(D.paths(R['W'])['root'], '확인_미실현.xlsx')
        wb = openpyxl.load_workbook(xp)
        ws = wb['미실현_재고 초안']
        C.true('마 머리행 검은 바탕 흰 글씨, 나눔바른고딕', ws['A1'].fill.fgColor.rgb in ('FF000000', '00000000') and ws['A1'].font.color.rgb == 'FFFFFFFF'
               and ws['A1'].font.name == FONT)
        C.true('마 금액 서식', ws.cell(2, 5).number_format == NUM)
        C.true('마 확인 칸 키인 색', ws.cell(2, 12).fill.fgColor.rgb == 'FFFFF2CC')
        C.true('마 날짜 칸 yyyy-mm-dd(시각 없음)', not date_cells(R['W']), str(date_cells(R['W'])[:3]))
        wsp = wb['자산 매매 산정 근거']
        C.true('마 자산 매매 산정 근거 차이 행', any(c.value == '차이' for c in wsp['A']))
        # apply: 재고 한 행, 외부 처분일 채움
        dj = os.path.join(D.paths(R['W'])['draft'], '미실현_재고.json')
        before = len([x for x in consol_io.read_folder(R['inp']).get('미실현_재고') or [] if x and x[0]])
        wb = openpyxl.load_workbook(xp)
        w2 = wb['미실현_재고 초안']
        w2.cell(2, 12).value = 'O'
        w3 = wb['미실현_유형자산 초안']
        hd3 = [c.value for c in w3[1]]
        tprev_row = next((i for i in range(2, w3.max_row + 1) if w3.cell(i, 2).value == 'TPREV'), None)
        if tprev_row:
            w3.cell(tprev_row, hd3.index('확인') + 1).value = 'O'
        mk = os.path.join(T0, 'marks.xlsx')
        wb.save(mk)
        env = dict(os.environ, PYTHONDONTWRITEBYTECODE='1')
        p0 = subprocess.run([PY, CLI, 'apply', dj, R['inp'], '--marks', mk, '--sheet', '미실현_재고 초안'], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        mid = len([x for x in consol_io.read_folder(R['inp']).get('미실현_재고') or [] if x and x[0]])
        C.true('마 apply 미리 보기는 입력 폴더를 바꾸지 않음', p0.returncode == 0 and mid == before, p0.stdout[-200:])
        p1 = subprocess.run([PY, CLI, 'apply', dj, R['inp'], '--marks', mk, '--sheet', '미실현_재고 초안', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        after = len([x for x in consol_io.read_folder(R['inp']).get('미실현_재고') or [] if x and x[0]])
        C.true('마 확인 O 한 행만 옮김', p1.returncode == 0 and (after == before + 1 or '같은행건너뜀' in p1.stdout), p1.stdout[-300:])
        if tprev_row:
            dp = os.path.join(D.paths(R['W'])['draft'], '미실현_유형자산.json')
            p2 = subprocess.run([PY, CLI, 'apply', dp, R['inp'], '--marks', mk, '--sheet', '미실현_유형자산 초안', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
            rows = consol_io.read_folder(R['inp']).get('미실현_유형자산') or []
            tp = [x for x in rows if x and x[0] == 'TPREV']
            want = next(t['처분일'] for t in R['truth']['ext'])
            got = tp[0][12] if tp and len(tp[0]) > 12 else None
            got = got.isoformat()[:10] if isinstance(got, (dt.date, dt.datetime)) else (str(got)[:10] if got else None)
            C.true('마 전기 거래 행은 새 행 없이 외부 처분일 빈 칸만 채움', p2.returncode == 0 and len(tp) == 1 and got == want, f'{p2.stdout[-300:]} {tp}')
        # ------------------------------------------------ 바 CLI
        p3 = subprocess.run([PY, CLI, 'unreal', R5['W'], '--input', R5['inp']], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 CLI unreal 종료 코드 3(여쭐 내용)', p3.returncode == 3, (p3.stderr or p3.stdout)[-300:])
        aj = os.path.join(T0, 'ans.json')
        json.dump(GU.margins(R5['truth']), open(aj, 'w', encoding='utf-8'), ensure_ascii=False)
        p4 = subprocess.run([PY, CLI, 'unreal', R5['W'], '--input', R5['inp'], '--answers', aj], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 CLI unreal 답을 주면 종료 코드 0', p4.returncode == 0, (p4.stderr or p4.stdout)[-300:])
        C.true('바 CLI 출력에 파일 경로·영문 판정 없음', T0 not in p4.stdout and not re.search(r'PASS|FAIL|\\\\|' + re.escape(os.path.expanduser('~')), p4.stdout), p4.stdout[-300:])
        os.makedirs(os.path.join(T0, 'empty'), exist_ok=True)
        p5 = subprocess.run([PY, CLI, 'unreal', os.path.join(T0, 'empty')], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 거래처 사전이 없으면 정중히 여쭘(종료 코드 2)', p5.returncode == 2 and '주시겠어요' in p5.stdout, p5.stdout)
        h = subprocess.run([PY, CLI, '--help'], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 도움말에 unreal', 'unreal' in h.stdout)
        # ------------------------------------------------ 사 사례 역생성
        root = os.path.join(SCRIPTS, '..', 'cases')
        picked = []
        for c in sorted(os.listdir(root)):
            d = os.path.join(root, c)
            if not os.path.isdir(os.path.join(d, 'input')):
                continue
            s2 = add_cash(G.spec_from_case(d))
            if any(r[2] not in ('지배', '종속') for r in s2.get('회사') or []) or s2.get('소유관계'):
                continue
            n = len([x for x in range(1, 7) if (s2.get('설정') or {}).get(f'기준일{x}')])
            if [x for x in s2.get('미실현_재고') or [] if x and x[0] == n and (x[3] or 0) > 0] or \
                    [x for x in s2.get('미실현_유형자산') or [] if x and x[1]]:
                picked.append((c, s2))
            if len(picked) >= 10:
                break
        okc = 0
        for c, s2 in picked:
            R6 = pipeline(s2, os.path.join(T0, c), seed=1, formats={r[0]: ('A1', 'D1') for r in s2['회사']}, extra_ppe=False, allow=False)
            pr = compare(R6['truth'], R6['W'], ppe_accts=False, allow=False)
            ok = R6['parse'] == 0 and R6['code'] in (0, 3) and not pr
            okc += ok
            C.true(f'사 {c} 초안 = 정답', ok, f"{R6['parse']} {R6['code']} {pr}")
        C.true('사 사례 10건', len(picked) == 10, str([c for c, _ in picked]))
        # ------------------------------------------------ 아 사용자 문구 전수 검사(parse, party, accounts, ic, equity, unreal)
        sp8, _ = SR.gen(10, dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=True, div=True, ic_inv=True, ic_ppe=True, events=True, multi=False,
                                                              assoc=True, pref=False, cc=False)))
        T8 = os.path.join(T0, 'a8')
        mp8, tr8 = GE.build_eq(sp8, os.path.join(T8, 'src'), seed=10)
        W8 = os.path.join(T8, 'work')
        scan(mp8, W8)
        cmd_party.make(W8, answers=GE.answers(tr8))
        cmd_accounts.make(W8)
        inp8 = os.path.join(T8, 'input')
        consol_cases.materialize(sp8, inp8)
        cmd_ic.make(W8, inp8)
        cmd_equity.make(W8, inp8)
        cmd_unreal.make(W8, inp8)
        names8 = {c: v['이름'] for c, v in tr8['base']['companies'].items()}
        for nm, Wx, nms in (('지분·내부거래 합성', W8, names8), ('미실현 합성(답 없음)', R3['W'], {c: v['이름'] for c, v in tr3['base']['companies'].items()}),
                            ('미실현 합성(명세 없음, 질문)', R5['W'], {c: v['이름'] for c, v in R5['truth']['base']['companies'].items()})):
            tx = user_texts(Wx)
            b = banned(tx)
            C.true(f'아 {nm}: 여쭐 내용·확인용 엑셀 사용자 열 금지 표현 0건({len(tx)}칸)', not b and len(tx) > 50, str(b[:3]))
            qf = question_form(Wx, nms)
            C.true(f'아 {nm}: 여쭐 내용 형식(존댓말 끝맺음, 회사명(코드), 날짜, 금액 콤마)', not qf, str(qf[:3]))
            C.true(f'아 {nm}: 날짜 칸 yyyy-mm-dd', not date_cells(Wx), str(date_cells(Wx)[:3]))
        p6 = subprocess.run([PY, CLI, 'parse', mp8, os.path.join(T8, 'w2')], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('아 parse 출력에 검증 코드·영문 판정·경로 없음', not re.search(r'PASS|FAIL|"L\d\d|' + re.escape(os.path.expanduser('~')) + '|' + re.escape(T0), p6.stdout), p6.stdout[:300])
    return C.done()


if __name__ == '__main__':
    sys.exit(main())
