# -*- coding: utf-8 -*-
"""원천 스캔 2·3단계: 내부 채권채무·수익비용·배당·내부 현금흐름 초안, 양사 대사, 기말 시점차이.

합성 원천(_ledger_synth.build)을 parse, party, accounts 로 읽은 뒤 ic 를 돌려 정답(spec 의 당기 내부거래 행)과 맞춘다.
  가 5개 회사, 거래처 칸이 있는 형식(한 줄 완결형, 날마다 번호 재시작, 계정별원장), 시점차이 잡음
     기대: 채권채무·수익비용 초안 = 정답(판매회사 기말 출고분만 차이, 유형 시점차이), 배당 = 정답, 정답 CF내부거래 행이 초안에 모두 있음,
           시점차이 후보 = 정답 한 건, 짝지은 쌍 유형 일치, 자체 검증 PASS, 질문이 남아 종료 코드 3, 처리 회사 답을 주면 0
  나 기본 형식 순환(채움형, 적요에만 거래처): 양쪽이 보이는 쌍은 정답, 한쪽만 보이는 쌍은 그 쪽 금액이 정답이고 유형 한쪽만 있음,
     적요 장부 행은 비고에 확인 부탁
  다 잡음 주입(표준 줄): 외화 대여금 환산 차이 -> 환율 차이, 비슷한 이름 거래처 매출 -> 초안 밖 거래처 후보, 외부 거래처 매출 -> 초안 밖
  라 쌍 대사 규칙(손으로 만든 집계): 계정 분류 차이(나뉘어 계상, 자산 계상), 한쪽만 있음, 허용오차, 금액 차이
  마 확인용 엑셀 하우스 스타일, 사용자 문구 금지 표현 0건, apply(확인 O 행만, --yes 일 때만)
  바 CLI ic 종료 코드(거래처 사전 없음 2, 질문 3, 답 0), 기준일 번호를 모르면 여쭘
  사 기존 사례 입력 JSON 에서 만든 원천: 초안 = 정답
"""
import datetime as dt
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
import synth_random as SR  # noqa: E402
import consol_cases  # noqa: E402
from ledger import draft as D, ic as I, cmd_party, cmd_accounts, cmd_ic  # noqa: E402
from ledger.cmd_parse import scan  # noqa: E402
from ledger.schema import read_csv, write_csv, JournalLine, J_FIELDS  # noqa: E402

PY = sys.executable
CLI = os.path.join(SCRIPTS, 'consol_ledger.py')
SYN_FORCE = dict(one_ccy=True, features=dict(ic_bal=True, ic_loan=True, div=True, ic_inv=True, ic_ppe=True, events=True, multi=False,
                                             assoc=False, pref=False, cc=False))
FULL = ['A1', 'A1D', 'B1']
BAN = [r'누락', r'재요청', r'임의값', r'FAIL', r'PASS', r'(?<![A-Za-z])[LVQ]\d{2}(?!\d)', r'경로', r'\.xlsx', r'\.json', r'[a-z]+_[a-z_]+',
       r'[—→←⇒]', r'치명', r'결함']
NAMES = ('채권채무', '수익비용', '배당', 'CF내부거래')


def answers(truth):
    cos = truth['companies']
    par = next(c for c, v in cos.items() if v['구분'] == '지배')
    return {'Q06': {'지배기업': {'코드': par, '회사명': cos[par]['이름']},
                    '종속기업': [{'코드': c, '회사명': v['이름']} for c, v in cos.items() if c != par]}}


def prepare(sp, T, full=True, seed=1, fm=None):
    cos = [r[0] for r in sp['회사'] if r[2] in ('지배', '종속')]
    if fm is None and full:
        fm = {c: (FULL[i % 3], 'D1' if i % 2 == 0 else 'D2') for i, c in enumerate(cos)}
    mp, truth = G.build(sp, os.path.join(T, 'src'), seed=seed, formats=fm)
    W = os.path.join(T, 'work')
    pc = scan(mp, W)['종료코드']
    cmd_party.make(W, answers=answers(truth), alias={c: {'사업자번호': [v['사업자번호']]} for c, v in truth['companies'].items()})
    cmd_accounts.make(W)
    inp = os.path.join(T, 'input')
    consol_cases.materialize(sp, inp)
    return truth, W, inp, pc


def drafts(W):
    return {n: D.jload(os.path.join(D.paths(W)['draft'], f'{n}.json')) for n in NAMES}


def ic_data(W):
    return D.jload(os.path.join(D.paths(W)['root'], '내부거래대사.json'))


def compare(truth, W, sp, cf=True):
    """초안과 정답 대조. 판매회사 기말 출고분(시점차이 잡음)은 판매회사 금액에서 뺀다. 반환 문제 목록."""
    dl = drafts(W)
    probs = []
    accs = {}
    for r in sp.get('잔액') or []:
        accs.setdefault(r[0], set()).add(r[1])

    def has(co, a):
        # 생성기는 잔액 시트에 있는 계정으로만 전표를 만든다(없는 계정의 정답 행은 원천에 나타나지 않음)
        return a in accs.get(co, ()) or G.ALT.get(a) in accs.get(co, ())
    tim = {(t['판매'], t['매입']): t['금액'] for t in truth['timing']}

    def chk(name, trows):
        got = []
        for r in dl[name]['행']:
            v = list(r['값'])
            t = tim.get((v[1], v[4]), 0)
            if t and v[3] - v[6] == t:
                v[3] -= t
            if v[3] or v[6]:
                got.append(tuple(v[1:7]))
        want = [tuple(r[1:7]) for r in trows if (r[3] or r[6]) and has(r[1], r[2]) and has(r[4], r[5])]
        if sorted(got) != sorted(want):
            probs.append((name, sorted(set(got) - set(want))[:3], sorted(set(want) - set(got))[:3]))
    chk('채권채무', truth['ic_bal'])
    chk('수익비용', truth['ic_pl'])
    gd = sorted(tuple(r['값'][1:6]) for r in dl['배당']['행'])
    wd = sorted((r[1], r[2], r[3], r[4], (r[5] or '') if r[2] != '외부' else '') for r in truth['div'] if r[3] and r[1] in truth['companies'])
    if gd != wd:
        probs.append(('배당', sorted(set(gd) - set(wd))[:3], sorted(set(wd) - set(gd))[:3]))
    rows = dl['CF내부거래']['행']
    if cf:
        k = dl['CF내부거래']['기준일번호'] if '기준일번호' in dl['CF내부거래'] else (rows[0]['값'][0] if rows else None)
        have = {tuple(r['값'][1:5]) for r in rows}
        miss = [tuple(r[1:5]) for r in sp.get('CF내부거래') or [] if r[0] == k and tuple(r[1:5]) not in have]
        if miss:
            probs.append(('CF내부거래', miss[:3]))
    gt = sorted((t['회사'], t['상대'], t['금액'], str(t['일자'])) for t in ic_data(W)['시점차이'])
    wt = sorted((t['판매'], t['매입'], t['금액'], t['일자']) for t in truth['timing'])
    if gt != wt:
        probs.append(('시점차이', gt[:3], wt[:3]))
    return probs


def add_cash(sp):
    """현금 계정이 없는 회사에 0 원 현금 계정을 더한다(생성기가 다른 계정을 현금 대용으로 쓰지 않게)."""
    sp = json.loads(json.dumps(sp))
    rows = sp.get('잔액') or []
    cos = list(dict.fromkeys(r[0] for r in rows))
    for c in cos:
        if not any(r[0] == c and any(k in str(r[1]) for k in ('현금', '예금')) for r in rows):
            n = max(len(r) for r in rows if r[0] == c)
            rows.append([c, '현금', '현금및현금성자산', '자산'] + [0] * (n - 4))
    return sp


def item(co, tgt, cat, amt, **kw):
    return dict(dict(co=co, tgt=tgt, cat=cat, amt=amt, refs=[], foreign=False, fc={}, cand=False, acct=cat), **kw)


def texts(path, skip=('근거 전표', '키', '전표', '짝 전표', '짝')):
    wb = openpyxl.load_workbook(path)
    out = []
    for ws in wb.worksheets:
        head = [c.value for c in ws[1]]
        for row in ws.iter_rows(min_row=1):
            for j, c in enumerate(row):
                if isinstance(c.value, str) and not c.value.startswith('=') and (c.row == 1 or head[j] not in skip):
                    out.append(c.value)
    return out


def main():
    C = Check('test_ledger_ic')
    with tmpdir() as T0:
        # ------------------------------------------------ 가
        T = os.path.join(T0, 'ga')
        sp, _ = SR.gen(11, SYN_FORCE)
        truth, W, inp, pc = prepare(sp, T)
        C.true('준비 parse 종료 코드 0', pc == 0)
        rep, err, code = cmd_ic.make(W, inp)
        C.true('가 실행', rep is not None, err or '')
        C.true('가 질문(시점차이 처리 회사)이 남아 종료 코드 3', code == 3 and rep['질문수'] == 1, str(rep and rep['질문수']))
        C.true('가 기준일 번호 = 입력 폴더 기준일 순번', rep['기준일번호'] == 3)
        pr = compare(truth, W, sp)
        C.true('가 초안 = 정답(채권채무, 수익비용, 배당, CF내부거래, 시점차이)', not pr, str(pr))
        ic = ic_data(W)
        C.true('가 자체 검증 모두 통과', all(g['결과'] == 'PASS' for g in ic['검증']), str(ic['검증']))
        tim = truth['timing'][0]
        for nm in ('채권채무', '수익비용'):
            ps = ic[nm]
            tp = [p for p in ps if p['유형'] == '시점차이']
            C.true(f'가 {nm} 시점차이 쌍 = 판매·매입 회사, 차이 = 출고분', len(tp) == 1 and tuple(tp[0]['쌍']) == (tim['판매'], tim['매입'])
                   and tp[0]['차이'] == tim['금액'], str([(p['쌍'], p['차이']) for p in tp]))
            C.true(f'가 {nm} 나머지 쌍은 일치', all(p['유형'] == '일치' for p in ps if p['유형'] != '시점차이'), str({p['유형'] for p in ps}))
        tc = ic['시점차이'][0]
        C.true('가 시점차이 추정 유형 미착품(판매회사만 인식)', tc['유형'] == '미착품' and tc['성격'] == '판매')
        C.true('가 기말 전표 짝 목록 형식', isinstance(ic['기말짝'], list) and all(p['판정'].startswith('짝지음') for p in ic['기말짝']))
        cfr = drafts(W)['CF내부거래']['행']
        C.true('가 CF내부거래 초안 있음(정답 4행 포함)', len(cfr) >= 4)
        C.true('가 배당 현금은 CF내부거래 초안에 넣지 않음(엔진 자동 제거)', not [r for r in cfr if '배당' in r['값'][3]])
        C.true('가 정답 CF 항목은 입력 폴더 회사 현금흐름표 항목 이름', all('기본값' not in r['비고'] for r in cfr if r['값'][2] in ('투자', '재무')))
        bsr = drafts(W)['채권채무']['행']
        C.true('가 초안 확인 칸은 모두 false', all(not r['확인'] for n in NAMES for r in drafts(W)[n]['행']))
        C.true('가 근거 전표번호가 붙음', all(r['근거'] for r in bsr))
        C.true('가 원천 계정명이 입력 시트 계정으로 대응', any('계정명 대응' in r['비고'] for r in bsr + drafts(W)['수익비용']['행']))
        qs = D.jload(os.path.join(D.paths(W)['root'], '여쭐질문_내부거래.json'))
        q = qs[0]['문구']
        C.true('가 질문 문구 정중(존댓말, 금지 표현 없음)', q.endswith('주시겠어요?') and not [b for b in BAN if re.search(b, q)], q)
        # 처리 회사 답 -> 0
        key = tc['키']
        rep2, _, code2 = cmd_ic.make(W, inp, answers={'시점차이': {key: tim['매입']}})
        C.true('가 처리 회사 답을 주면 종료 코드 0', code2 == 0 and rep2['질문수'] == 0, str(code2))
        C.true('가 답이 저장되어 다음 실행에도 유지', cmd_ic.make(W, inp)[2] == 0)
        C.true('가 초안 비고에 처리 회사', any(f"처리 회사 " in r['비고'] and f"({tim['매입']})" in r['비고'] for r in drafts(W)['채권채무']['행']))
        # 확인용 엑셀 처리 회사 칸으로 답
        os.remove(os.path.join(D.paths(W)['root'], '내부거래_답변.json'))
        C.true('가 답을 지우면 다시 3', cmd_ic.make(W, inp)[2] == 3)
        x = os.path.join(D.paths(W)['root'], '확인_내부거래.xlsx')
        wb = openpyxl.load_workbook(x)
        ws = wb['시점차이']
        hd = [c.value for c in ws[1]]
        ws.cell(2, hd.index('처리 회사') + 1).value = tim['판매']
        mk = os.path.join(T, '표시.xlsx')
        wb.save(mk)
        C.true('가 확인용 엑셀 처리 회사 칸으로 답 -> 0', cmd_ic.make(W, inp, marks=mk)[2] == 0)
        # ------------------------------------------------ 마 (가 산출로)
        wb = openpyxl.load_workbook(x)
        C.true('마 시트 순서', wb.sheetnames[:4] == ['채권채무 대사', '수익비용 대사', '배당 대사', '내부 현금흐름'], str(wb.sheetnames))
        ws = wb['채권채무 대사']
        hd = [c.value for c in ws[1]]
        C.true('마 머리행 검은 바탕 흰 글씨 나눔바른고딕', ws.cell(1, 1).fill.fgColor.rgb == 'FF000000' and ws.cell(1, 1).font.color.rgb == 'FFFFFFFF'
               and ws.cell(1, 1).font.name == '나눔바른고딕')
        C.true('마 금액 서식', ws.cell(2, hd.index('채권 장부 금액') + 1).number_format == '#,##0;[Red](#,##0);-')
        C.true('마 차이 열은 수식', str(ws.cell(2, hd.index('차이') + 1).value).startswith('='))
        C.true('마 표 아래 검증행 라벨 차이', ws.cell(ws.max_row, 1).value == '차이')
        C.true('마 확인 칸 키인 노랑', ws.cell(2, hd.index('확인') + 1).fill.fgColor.rgb == 'FFFFF2CC')
        C.true('마 명세 비교 열(거래처 잔액명세 기말)', all(ws.cell(r, hd.index('채권 명세 금액') + 1).value is not None for r in range(2, ws.max_row)))
        hits = [(t, b) for t in texts(x) for b in BAN if re.search(b, t)]
        C.true('마 사용자 문구 금지 표현 0건', not hits, str(hits[:3]))
        C.true('마 문서 속성 작성자 비움', wb.properties.creator in (None, ''))
        # apply: 확인 O 2행만
        n_before = len([r for r in openpyxl.load_workbook(os.path.join(inp, '02_내부거래.xlsx'))['채권채무'].iter_rows(min_row=2, values_only=True)
                        if any(v not in (None, '') for v in r)])
        wb = openpyxl.load_workbook(x)
        ws = wb['채권채무 대사']
        hd = [c.value for c in ws[1]]
        ws.cell(2, hd.index('확인') + 1).value = 'O'
        mk2 = os.path.join(T, '확인표시.xlsx')
        wb.save(mk2)
        dj = os.path.join(D.paths(W)['draft'], '채권채무.json')
        env = dict(os.environ, PYTHONDONTWRITEBYTECODE='1')
        p0 = subprocess.run([PY, CLI, 'apply', dj, inp, '--marks', mk2, '--sheet', '채권채무 대사'], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        n_mid = len([r for r in openpyxl.load_workbook(os.path.join(inp, '02_내부거래.xlsx'))['채권채무'].iter_rows(min_row=2, values_only=True)
                     if any(v not in (None, '') for v in r)])
        C.true('마 apply --yes 없으면 입력 폴더 그대로', p0.returncode == 0 and n_mid == n_before, (p0.stderr or '')[-200:])
        p1 = subprocess.run([PY, CLI, 'apply', dj, inp, '--marks', mk2, '--sheet', '채권채무 대사', '--yes'], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        ws2 = openpyxl.load_workbook(os.path.join(inp, '02_내부거래.xlsx'))['채권채무']
        rows = [r for r in ws2.iter_rows(min_row=2, values_only=True) if any(v not in (None, '') for v in r)]
        first = drafts(W)['채권채무']['행'][0]['값']
        C.true('마 apply --yes 확인 O 1행만 붙음(이미 같은 행이면 건너뜀)', p1.returncode == 0 and
               (len(rows) == n_before + 1 or (len(rows) == n_before and '같은행건너뜀' in p1.stdout)), p1.stdout[-300:])
        C.true('마 붙은 행 = 초안 값', any(tuple(r[:7]) == tuple(first[:7]) for r in rows))
        # ------------------------------------------------ 바 CLI
        p2 = subprocess.run([PY, CLI, 'ic', W, '--input', inp], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 CLI ic 종료 코드 0(답 있음)', p2.returncode == 0, (p2.stderr or p2.stdout)[-300:])
        p3 = subprocess.run([PY, CLI, 'ic', os.path.join(T, '빈작업')], capture_output=True, text=True, encoding='utf-8', errors='replace', env=env)
        C.true('바 거래처 사전이 없으면 정중히 여쭘(exit 2)', p3.returncode == 2 and '주시겠어요' in p3.stdout, p3.stdout)
        rep4, _, code4 = cmd_ic.make(W, None)
        qs4 = D.jload(os.path.join(D.paths(W)['root'], '여쭐질문_내부거래.json'))
        C.true('바 입력 폴더도 번호도 없으면 기준일 번호를 여쭘(초안 쓰지 않음)', code4 == 3 and not rep4['초안'] and
               any('몇 번째 기준일' in q['문구'] for q in qs4))
        C.true('바 기준일 번호를 주면 초안', cmd_ic.make(W, None, K=3)[0]['초안'])
        # ------------------------------------------------ 다 잡음 주입
        loan = [r for r in truth['ic_bal'] if '대여금' in r[2]]
        if loan:
            lender, borrower = loan[0][1], loan[0][4]
            pairs = []
            for co in (lender, borrower):
                fp = os.path.join(D.paths(W)['std'], f'분개_{co}.csv')
                ls = read_csv(fp, JournalLine)
                hit = [ln for ln in ls if ('대여금' in ln.acct_name or '차입금' in ln.acct_name) and (ln.debit or ln.credit) and
                       (ln.party_name or ln.party_code)]
                pairs.append((fp, ls, hit))
            amt = loan[0][3]
            fc = round(amt / 1350.0, 2)
            for fp, ls, hit in pairs:
                for ln in hit:
                    if (ln.debit or ln.credit) == amt:
                        ln.currency, ln.fc_amount = 'USD', fc
            fp, ls, hit = pairs[1]
            tgt = next(ln for ln in hit if ln.credit == amt)
            bump = amt * 2 // 1000
            tgt.credit += bump
            vk = tgt.voucher_key
            cash = next(ln for ln in ls if ln.voucher_key == vk and ln is not tgt and ln.debit)
            cash.debit += bump
            write_csv(fp, ls, J_FIELDS)
        # 비슷한 이름 거래처와 외부 거래처 매출(판매회사 = 지배기업)
        par = next(c for c, v in truth['companies'].items() if v['구분'] == '지배')
        pdata = D.jload(D.paths(W)['party'])
        simc = next(e for e in pdata['거래처'] if e['장부회사'] == par and e['판정'] == '후보' and e['거래처코드'])
        fp = os.path.join(D.paths(W)['std'], f'분개_{par}.csv')
        ls = read_csv(fp, JournalLine)
        base = next(ln for ln in ls if ln.acct_name in ('매출', '상품매출'))
        ar = next(ln for ln in ls if ln.acct_name in ('매출채권', '외상매출금'))
        for pc_, pn, amt_ in ((simc['거래처코드'], simc['거래처명'], 7_000_000), ('C9999', '서진상사', 9_000_000)):
            vk = f'{par}|Z{pc_}'
            for a, dr, cr in ((ar, amt_, 0), (base, 0, amt_)):
                ls.append(JournalLine(company=par, src_id='잡음', src_sheet='잡음', src_row=1, src_kind='journal', date=dt.date(2026, 6, 30),
                                      voucher_no=vk, voucher_key=vk, acct_code=a.acct_code, acct_name=a.acct_name, acct_norm=a.acct_norm,
                                      debit=dr, credit=cr, party_code=pc_, party_name=pn, party_norm=pn, memo='잡음 매출'))
        write_csv(fp, ls, J_FIELDS)
        rep5, _, code5 = cmd_ic.make(W, inp)
        ic5 = ic_data(W)
        if loan:
            lp = [p for p in ic5['채권채무'] if p['a'] and p['a']['cat'] == '대여금' and tuple(p['쌍']) == (lender, borrower)]
            C.true('다 외화 대여금 환산 차이 -> 환율 차이', lp and lp[0]['유형'] == '환율 차이' and lp[0]['차이'] == -bump,
                   str([(p['유형'], p['차이']) for p in lp]))
        pl5 = drafts(W)['수익비용']['행']
        C.true('다 비슷한 이름 거래처 매출은 초안 밖', not any(r['값'][1] == par and r['값'][4] == simc['대상회사'] and r['값'][3] in (7_000_000,)
                                                    for r in pl5))
        C.true('다 비슷한 이름 거래처는 거래처 후보 목록에', any(c['거래처'] == simc['거래처명'] for c in ic5['후보']))
        C.true('다 외부 거래처 매출은 초안 밖', compare(truth, W, sp) == [] or all(p[0] in ('채권채무',) for p in compare(truth, W, sp)),
               str(compare(truth, W, sp)))
        wbx = openpyxl.load_workbook(x)
        C.true('다 거래처 후보 시트', '거래처 후보' in wbx.sheetnames and wbx['거래처 후보'].max_row >= 2)
        # ------------------------------------------------ 나 기본 형식 순환
        T = os.path.join(T0, 'na')
        truth, W, inp, pc = prepare(sp, T, full=False, fm=dict(P=('A1', 'D1'), S1=('A1D', 'D2'), S2=('M', 'D1'), S3=('A2', 'D2'), S4=('B1', 'D1')))
        C.true('나 적요 장부 = 내부거래가 많은 회사', truth['memo_books'] == ['S2'], str(truth['memo_books']))
        rep, err, code = cmd_ic.make(W, inp)
        C.true('나 실행', rep is not None and code in (0, 3), str(err))
        ic = ic_data(W)
        tim = {(t['판매'], t['매입']): t['금액'] for t in truth['timing']}
        want = {('채권채무', r[1], r[4]): r for r in truth['ic_bal']}
        want.update({('수익비용', r[1], r[4]): r for r in truth['ic_pl']})
        bad = []
        for nm in ('채권채무', '수익비용'):
            for p in ic[nm]:
                ca, cb = p['쌍']
                w = want.get((nm, ca, cb))
                if w is None:
                    continue
                t = tim.get((ca, cb), 0)
                if p['a'] and p['b']:
                    if (p['a']['amt'] - (t if p['a']['amt'] - p['b']['amt'] == t else 0), p['b']['amt']) != (w[3], w[6]):
                        bad.append((nm, ca, cb, p['a']['amt'], p['b']['amt'], w[3], w[6]))
                else:
                    side_ = p['a'] or p['b']
                    exp = w[3] if p['a'] else w[6]
                    if p['유형'] not in ('한쪽만 있음', '시점차이') or side_['amt'] - (t if p['a'] else 0) not in (exp, exp + t):
                        bad.append((nm, ca, cb, p['유형'], side_['amt'], exp))
        C.true('나 보이는 쪽 금액 = 정답, 한쪽만 보이면 유형 표시', not bad, str(bad[:3]))
        mb = truth['memo_books']
        rows = drafts(W)['채권채무']['행'] + drafts(W)['수익비용']['행']
        mrows = [r for r in rows if set(mb) & {r['값'][1], r['값'][4]} and ((r['값'][1] in mb and r['값'][3]) or (r['값'][4] in mb and r['값'][6]))]
        C.true('나 적요 장부 금액이 든 행은 비고에 확인 부탁', mrows and all('적요에서 거래처를 찾음' in r['비고'] for r in mrows), str(len(mrows)))
        gt = {(t['회사'], t['상대'], t['금액']) for t in ic['시점차이']}
        C.true('나 정답 시점차이가 후보에 있음', all((t['판매'], t['매입'], t['금액']) in gt for t in truth['timing']))
        C.true('나 자체 검증 통과', all(g['결과'] == 'PASS' for g in ic['검증']))
        # ------------------------------------------------ 라 쌍 대사 규칙
        its = [item('A', 'B', '매출채권', 100_000), item('B', 'A', '매입채무', 70_000), item('B', 'A', '미지급금', 30_000),
               item('A', 'C', '대여금', 50_000), item('C', 'A', '차입금', 50_000),
               item('A', 'D', '미수금', 20_000), item('D', 'A', '미지급금', 19_500),
               item('A', 'E', '선급금', 8_000)]
        ps = I.pair_items(its, 'bs', tol=1)
        ty = {(p['쌍'], (p['a'] or {}).get('cat'), (p['b'] or {}).get('cat')): p['유형'] for p in ps}
        C.true('라 나뉘어 계상 -> 계정 분류 차이(두 줄 모두)', ty.get((('A', 'B'), '매출채권', '매입채무')) == '계정 분류 차이' and
               ty.get((('A', 'B'), None, '미지급금')) == '계정 분류 차이', str(ty))
        C.true('라 같은 금액 -> 일치', ty.get((('A', 'C'), '대여금', '차입금')) == '일치')
        C.true('라 금액 차이', ty.get((('A', 'D'), '미수금', '미지급금')) == '금액 차이')
        C.true('라 한쪽만 있음', ty.get((('A', 'E'), '선급금', None)) == '한쪽만 있음')
        ps2 = I.pair_items([item('A', 'D', '미수금', 20_000), item('D', 'A', '미지급금', 19_500)], 'bs', tol=1000)
        C.true('라 허용오차 이내 -> 일치', ps2[0]['유형'] == '일치')
        pl = [item('A', 'B', '매출', 500_000), item('B', 'A', '재고자산', 500_000, cap=True), item('A', 'B', '이자수익', 3_000),
              item('B', 'A', '이자비용', 3_000)]
        pp = I.pair_items(pl, 'pl', tol=1)
        tp = {((p['a'] or {}).get('cat'), (p['b'] or {}).get('cat')): p['유형'] for p in pp}
        C.true('라 매입회사 자산 계상 -> 계정 분류 차이', tp.get(('매출', '재고자산')) == '계정 분류 차이', str(tp))
        C.true('라 이자 일치', tp.get(('이자수익', '이자비용')) == '일치')
        fxp = I.pair_items([item('A', 'B', '매출채권', 1_000_000, foreign=True, fc={'USD': 740.0}),
                            item('B', 'A', '매입채무', 1_012_000, foreign=True, fc={'USD': -740.0})], 'bs', tol=1)
        C.true('라 같은 외화 금액, 원화만 다름 -> 환율 차이', fxp[0]['유형'] == '환율 차이')
        tmp = I.pair_items([item('A', 'B', '매출채권', 110_000), item('B', 'A', '매입채무', 100_000)], 'bs', tol=1,
                           tim=[dict(회사='A', 상대='B', 금액=10_000)])
        C.true('라 시점차이 후보 금액 = 차이 -> 시점차이', tmp[0]['유형'] == '시점차이')
        # ------------------------------------------------ 사 사례 역생성
        root = os.path.join(SCRIPTS, '..', 'cases')
        picked, fam = [], {}
        for c in sorted(os.listdir(root)):
            d = os.path.join(root, c)
            f = c.rsplit('-', 1)[0]
            if not os.path.isdir(os.path.join(d, 'input')) or f not in ('C-ICT', 'C-NCI', 'C-CF', 'C-EQM') or fam.get(f, 0) >= 2:
                continue
            s2 = add_cash(G.spec_from_case(d))
            if s2.get('채권채무') or s2.get('수익비용') or s2.get('배당'):
                picked.append((c, s2))
                fam[f] = fam.get(f, 0) + 1
        for c, s2 in picked:
            T = os.path.join(T0, c)
            tr, W2, inp2, pc2 = prepare(s2, T)
            r2, e2, k2 = cmd_ic.make(W2, inp2)
            pr = compare(tr, W2, s2, cf=False)  # 사례 CF내부거래(출자 등)는 생성기가 전표로 만들지 않는다
            C.true(f'사 {c} 초안 = 정답', pc2 == 0 and k2 in (0, 3) and not pr, f'{pc2} {k2} {pr}')
        C.true('사 사례 4개 주제 8건', len(picked) == 8, str([c for c, _ in picked]))
    return C.done()


if __name__ == '__main__':
    sys.exit(main())
