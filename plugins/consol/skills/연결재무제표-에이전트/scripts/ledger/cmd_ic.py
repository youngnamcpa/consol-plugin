# -*- coding: utf-8 -*-
"""ic: 내부 채권채무·수익비용·배당·내부 현금흐름 초안과 양사 대사, 기말 시점차이 목록. parse·party·accounts 뒤에 돌린다.

산출(작업 폴더 원천스캔/)
  초안/채권채무.json, 초안/수익비용.json, 초안/배당.json, 초안/CF내부거래.json   02_내부거래 같은 이름 시트 형식(확인 false)
  내부거래대사.json      집계·쌍 대사·시점차이·현금 짝짓기·자체 검증
  확인_내부거래.xlsx     양사 대사표(장부, 명세, 차이, 근거 전표, 입력 시트 비교), 시점차이 처리 회사 키인 칸
  여쭐질문_내부거래.json  시점차이 처리 회사, 기준일 번호
  내부거래_답변.json      시점차이 처리 회사 답(--answers, --marks 로 더한다)
입력 폴더는 바꾸지 않는다. 확인 칸에 O 를 적은 행만 apply --yes 로 옮긴다.
종료 코드: 0 정상, 1 자체 검증 실패, 2 준비 안 됨(거래처 사전 없음), 3 여쭐 질문 남음.
"""
import json
import os

from .cli import command
from . import draft as D
from . import ic as I
from .accounts import AccountMap
from .common import parse_date, co_label, emit, gate_kr, won
from .party import PartyDict
from .xlsx import write_book, read_marks

HEADS = {
    '채권채무': ['기준일 번호', '채권회사', '채권 계정', '채권 금액(표시통화)', '채무회사', '채무 계정', '채무 금액(표시통화)', '적요'],
    '수익비용': ['기준일 번호', '수익회사', '수익 계정', '수익 금액(표시통화)', '비용회사', '비용 계정', '비용 금액(표시통화)', '적요'],
    '배당': ['기준일 번호', '지급회사', '수취회사(회사코드/외부)', '지급 총액(표시통화)', '지배기업 수취액(표시통화)', '배당금수익 계정', '적요',
           '배당 구분(보통주/우선주/취득전, 공란 = 보통주)', '배당일(지분변동 이벤트가 있는 연도에 입력, 공란 = 이벤트 뒤 배당으로 가정)'],
    'CF내부거래': ['기준일 번호', '회사코드', '활동(영업/투자/재무)', 'CF 항목', '제거액(표시통화, 그 회사 CF 부호)', '적요'],
}
X_NAME = '확인_내부거래.xlsx'
SH = dict(bs='채권채무 대사', pl='수익비용 대사', div='배당 대사', cf='내부 현금흐름', tim='시점차이', tp='기말 전표 짝', cash='현금 짝짓기', cand='거래처 후보')



def _nm(pdict, code):
    """여쭐 문구용 회사 이름(거래처 사전 명칭, 없으면 코드)."""
    c = (getattr(pdict, 'companies', None) or {}).get(code) or {}
    nm = (c.get('명칭') or [None])[0]
    return co_label(code, nm)

def _vno(no):
    no = str(no or '').split('|')[-1]
    return f'(전표 {no})' if no else ''


def paths(work):
    P = D.paths(work)
    r = P['root']
    return dict(P, ic=os.path.join(r, '내부거래대사.json'), x_ic=os.path.join(r, X_NAME), q_ic=os.path.join(r, '여쭐질문_내부거래.json'),
                a_ic=os.path.join(r, '내부거래_답변.json'))


def _note(*xs):
    return '; '.join(x for x in xs if x)


def _cnote(pdict, *items):
    out = []
    for it in items:
        if not it:
            continue
        if it.get('cand'):
            out.append(f"{_nm(pdict, it['co'])} 장부는 적요에서 거래처를 찾음(확인 필요)")
        if it.get('prop'):
            out.append(f"{_nm(pdict, it['co'])} 손익 줄은 같은 전표의 거래처로 판정")
        if 'open_known' in it and not it['open_known']:
            out.append(f"{_nm(pdict, it['co'])} 거래처별 기초 잔액 자료 없음(당기 증감만 반영)")
    return out


def _have_bs(have, a, ac, b, bc):
    for r in have:
        if str(r[1] or '') == a and str(r[2] or '') == ac and str(r[4] or '') == b and str(r[5] or '') == bc:
            return r[3], r[6]
    return None, None


def make(work, input_folder=None, K=None, tol=None, fx_tol=0.03, window=10, cash_window=5, answers=None, marks=None):
    P = paths(work)
    if not os.path.exists(P['party']):
        return None, '거래처 사전이 아직 없습니다. 거래처 사전을 먼저 만들어 주시겠어요?', 2
    man = D.jload(P['manifest'], {}) or {}
    end = parse_date(man.get('기준일'))
    if end is None:
        return None, '원천 자료의 기준일을 찾지 못했습니다. 스캔 대상 목록에 기준일을 적어 주시겠어요?', 2
    info = I.input_info(input_folder) if input_folder else dict(dates=[], accts={}, cf={}, tol=None, have={})
    questions = []
    if K is None and end in info['dates']:
        K = info['dates'].index(end) + 1
    if K is None:
        questions.append(dict(번호=1, 문구=f'원천 자료 기준일 {end.isoformat()}이 입력 양식의 몇 번째 기준일인지 알려 주시겠어요?', 키='기준일 번호'))
    tol = tol if tol is not None else (info['tol'] if info['tol'] is not None else 1)
    J, B = D.load_std(work)
    pdict = PartyDict.load(P['party'])
    amap = AccountMap.load(P['acct_ov'])
    S = I.collect(J, pdict, amap)
    bs = I.bs_items(S, B, pdict, amap)
    pl = I.pl_items(S)
    tpairs, tcands = I.timing(S, end, window, tol)
    # 시점차이 처리 회사 답
    ans = D.jload(P['a_ic'], {}) or {}
    ans.setdefault('시점차이', {})
    if answers:
        a2 = D.jload(answers, {}) if isinstance(answers, str) else answers
        ans['시점차이'].update((a2 or {}).get('시점차이') or {})
    if marks:
        for r in read_marks(marks, SH['tim'], ['키'], mark_col='처리 회사'):
            ans['시점차이'][str(r['키'])] = str(r['처리 회사']).strip()
    if ans['시점차이']:
        D.jdump(P['a_ic'], ans)
    for t in tcands:
        t['처리'] = ans['시점차이'].get(t['키'], '')
        cn, sn = _nm(pdict, t['회사']), _nm(pdict, t['상대'])
        t['문구'] = (f"{cn} 장부의 {t['일자'].isoformat()} {sn} 상대 거래 {won(t['금액'])}{_vno(t['전표'])}이 {sn} 장부에서 보이지 않습니다. "
                   f"{t['유형']} 같은 기말 시점차이로 보이는데, 어느 회사 장부 기준으로 맞출지 알려 주시겠어요?")
        if not t['처리']:
            questions.append(dict(번호=len(questions) + 1, 문구=t['문구'], 키=t['키']))
    bsp = I.pair_items(bs, 'bs', tol, fx_tol, tcands)
    plp = I.pair_items(pl, 'pl', tol, fx_tol, tcands)
    divs = I.dividends(S, amap)
    cev, cfrows = I.cash_flows(S, bs, info['cf'], cash_window, tol)
    Kv = K if K is not None else ''
    acc = info['accts']

    def acct(it):
        if not it:
            return '', ''
        return I.map_account(acc, amap, it['co'], it['acct'], it['cat'])
    # ---- 초안 행 ----
    drafts = {}
    tim_note = {}
    for t in tcands:
        tim_note.setdefault(frozenset((t['회사'], t['상대'])), []).append(t)

    def rows_pair(pairs, kind):
        rows, xrows = [], []
        for p in pairs:
            a, b = p['a'], p['b']
            if kind == 'pl' and a is None and b is not None and b.get('cap'):
                continue
            ca, cb = p['쌍']
            (aa, an), (ba, bn) = acct(a), acct(b)
            av = a['amt'] if a else 0
            bv = b['amt'] if b else 0
            if kind == 'pl' and b is not None and b.get('cap'):
                ba, bv, bn = '', 0, f"{_nm(pdict, cb)} 장부는 {b['acct']} 자산 계정으로 계상 {won(b['amt'])}"
            memo = ('내부 ' + '·'.join(x for x in ((a or {}).get('cat'), (b or {}).get('cat')) if x)) if kind == 'bs' else \
                ('내부 ' + ((a or b)['cat']))
            ts = [f"{_nm(pdict, t['회사'])} {t['일자'].isoformat()} {won(t['금액'])}" + (f", 처리 회사 {_nm(pdict, t['처리'])}" if t['처리'] else '')
                  for t in tim_note.get(frozenset((ca, cb)), [])] if p['유형'] == '시점차이' else []
            typ = p['유형'] if p['유형'] not in ('일치', '시점차이') else ''
            note = _note(typ + (f' {won(p["차이"])}' if typ and p['차이'] else ''), an, bn, *(_cnote(pdict, a, b)),
                         (f"시점차이 {won(p['차이'])}(" + '; '.join(ts) + ')') if ts else '')
            refs = ((a or {}).get('refs') or [])[:6] + ((b or {}).get('refs') or [])[:6]
            val = [Kv, ca, aa, av, cb, ba, bv, memo]
            rows.append(dict(값=val, 근거=refs, 비고=note))
            have = info['have'].get('채권채무' if kind == 'bs' else '수익비용') or []
            hv = _have_bs(have, ca, aa, cb, ba)
            xrows.append(dict(p=p, val=val, note=note, refs=refs, have=hv))
        return rows, xrows
    bs_rows, bs_x = rows_pair(bsp, 'bs')
    pl_rows, pl_x = rows_pair(plp, 'pl')
    div_rows = []
    for d in divs:
        typ = d['유형'] if d['유형'] not in ('일치', '외부 지급') else ''
        note = _note(typ, '수취회사 장부는 적요에서 거래처를 찾음(확인 필요)' if d.get('후보') else '',
                     '지급 총액은 지급회사 장부에서 찾지 못함' if d['총액'] is None else '')
        val = [Kv, d['지급회사'], d['수취회사'], d['총액'] if d['총액'] is not None else '', d.get('금액', 0) if d['수취회사'] != '외부' else 0,
               d['계정'] if d['수취회사'] != '외부' else '', '내부 배당' if d['수취회사'] != '외부' else '외부 주주 배당', None,
               d['일자'].isoformat() if d['일자'] else None]
        div_rows.append(dict(값=val, 근거=d['근거'], 비고=note, d=d))
    cf_rows = []
    for r in cfrows:
        note = _note('항목 이름은 기본값(회사 현금흐름표 항목 확인 필요)' if r['항목근거'] == '기본 이름' else '',
                     '간접법 운전자본: 내부 잔액 증감' if r['출처'] == '내부 잔액 증감' else '',
                     '적요에서 거래처를 찾음(확인 필요)' if r['후보'] else '')
        cf_rows.append(dict(값=[Kv, r['회사'], r['활동'], r['항목'], r['금액'], f"{_nm(pdict, r['상대'])} 내부 현금흐름"], 근거=r['근거'], 비고=note, r=r))
    can_write = K is not None
    out_paths = {}
    if can_write:
        for name, rows in (('채권채무', bs_rows), ('수익비용', pl_rows), ('배당', div_rows), ('CF내부거래', cf_rows)):
            out_paths[name] = D.write_draft(work, name, '02_내부거래', name, HEADS[name],
                                           [dict(값=r['값'], 근거=r['근거'], 비고=r['비고']) for r in rows], as_of=end)
    # ---- 자체 검증 ----
    gates = []

    def cover(items, pairs, label):
        # 자산 계상 매입은 짝 없는 수익과 맞을 때만 대사표에 들어가므로 양쪽에서 뺀다
        need = sum(i['amt'] for i in items if i['amt'] and not i.get('cap'))
        got = sum((p['a']['amt'] if p['a'] else 0) + (p['b']['amt'] if (p['b'] and not p['b'].get('cap')) else 0) for p in pairs)
        n_i = sum(1 for i in items if i['amt'] and not i.get('cap'))
        n_p = sum((1 if p['a'] else 0) + (1 if (p['b'] and not p['b'].get('cap')) else 0) for p in pairs)
        ok = need == got and n_i == n_p
        gates.append(dict(내용=f'{label} 집계 항목이 대사표에 한 번씩', 결과='PASS' if ok else 'FAIL', 상세=f'집계 {n_i}건 {won(need)}, 대사표 {n_p}건 {won(got)}'))
    cover([i for i in bs if I.side(i['cat']) in ('D', 'C')], bsp, '채권채무')
    cover([i for i in pl if i['cat'] in I.REV_CATS + I.EXP_CATS], plp, '수익비용')
    tot_cash = sum(e['금액'] for e in cev if e['구분'] == 'cf')
    tot_cf = sum(r['금액'] for r in cfrows if r['출처'] == '현금 전표')
    gates.append(dict(내용='내부 현금 전표(투자·재무·이자) 합 = 초안 합', 결과='PASS' if tot_cash == tot_cf else 'FAIL',
                      상세=f'전표 {won(tot_cash)}, 초안 {won(tot_cf)}'))
    ints = all(isinstance(v, int) for r in bs_rows + pl_rows for v in (r['값'][3], r['값'][6]))
    gates.append(dict(내용='초안 금액 정수 원', 결과='PASS' if ints else 'FAIL', 상세=''))
    fails = [g for g in gates if g['결과'] == 'FAIL']
    # ---- 저장 ----
    data = dict(기준일=end, 기준일번호=K, 허용오차=tol,
                채권채무=[_pj(p) for p in bsp], 수익비용=[_pj(p) for p in plp],
                배당=[{k: v for k, v in d.items()} for d in divs], 시점차이=tcands, 기말짝=tpairs,
                현금=[{k: v for k, v in e.items()} for e in cev], CF내부거래=cfrows,
                후보=[dict(회사=x.co, 상대=x.tgt, 계정=x.ln.acct_name, 거래처=x.ln.party_name, 차변=x.ln.debit, 대변=x.ln.credit, 근거=x.ln.ref())
                    for x in S.cands], 검증=gates)
    D.jdump(P['ic'], data)
    D.jdump(P['q_ic'], questions)
    _excel(P, bs_x, pl_x, div_rows, cf_rows, tcands, tpairs, cev, S.cands, questions)
    cnt = lambda ps: {t: sum(1 for p in ps if p['유형'] == t) for t in sorted({p['유형'] for p in ps})}  # noqa: E731
    rep = dict(기준일=end.isoformat(), 기준일번호=K, 채권채무=cnt(bsp), 수익비용=cnt(plp), 배당=len(divs), CF내부거래=len(cfrows),
               시점차이=len(tcands), 거래처후보줄=len(S.cands), 질문수=len(questions), 검증=[gate_kr(g) for g in gates],
               초안=out_paths, 확인엑셀=P['x_ic'])
    code = 1 if fails else (3 if questions else 0)
    return rep, None, code


def _pj(p):
    def it(x):
        if not x:
            return None
        return {k: v for k, v in x.items() if k not in ('lines',)}
    return dict(a=it(p['a']), b=it(p['b']), 쌍=p['쌍'], 차이=p['차이'], 유형=p['유형'], 신호=p['신호'])


def _excel(P, bs_x, pl_x, div_rows, cf_rows, tcands, tpairs, cev, cands, questions):
    sheets = []
    for kind, xs in (('bs', bs_x), ('pl', pl_x)):
        lab = ('채권', '채무') if kind == 'bs' else ('수익', '비용')
        rows = []
        for i, x in enumerate(xs):
            r = i + 2
            p, v = x['p'], x['val']
            a_s = p['a'].get('sched') if (p['a'] and kind == 'bs') else None
            b_s = p['b'].get('sched') if (p['b'] and kind == 'bs') else None
            row = [f'D{i + 1:04d}', v[1], v[2], v[3]] + ([a_s] if kind == 'bs' else []) + [v[4], v[5], v[6]] + ([b_s] if kind == 'bs' else [])
            if kind == 'bs':
                row += [f'=D{r}-H{r}', f'=IF(E{r}="","",D{r}-E{r})', f'=IF(I{r}="","",H{r}-I{r})']
            else:
                row += [f'=D{r}-G{r}']
            row += [p['유형'], x['have'][0], x['have'][1], x['note'], ', '.join(x['refs']), None]
            rows.append(row)
        if kind == 'bs':
            head = ['초안번호', '채권회사', '채권 계정', '채권 장부 금액', '채권 명세 금액', '채무회사', '채무 계정', '채무 장부 금액', '채무 명세 금액', '차이',
                    '채권 명세 차이', '채무 명세 차이', '차이 유형', '입력 시트 채권', '입력 시트 채무', '비고', '근거 전표', '확인']
            money = (3, 4, 7, 8, 9, 10, 11, 13, 14)
            sums = {9: None, 10: None, 11: None}
            rc = 12
        else:
            head = ['초안번호', '수익회사', '수익 계정', '수익 장부 금액', '비용회사', '비용 계정', '비용 장부 금액', '차이', '차이 유형', '입력 시트 수익',
                    '입력 시트 비용', '비고', '근거 전표', '확인']
            money = (3, 6, 7, 9, 10)
            sums = {7: None}
            rc = 8
        sheets.append(dict(name=SH[kind], head=head, rows=rows, money=money, keyin=(len(head) - 1,), review_col=rc,
                           review_values=('금액 차이', '한쪽만 있음', '계정 분류 차이', '환율 차이', '시점차이'),
                           check=dict(label='차이', col=0, sums=sums) if rows else None))
    drows = []
    for i, x in enumerate(div_rows):
        r = i + 2
        d = x['d']
        drows.append([f'D{i + 1:04d}', d['지급회사'], d['수취회사'], d['총액'], d.get('지급측'), d.get('수취측'),
                      f'=IF(OR(E{r}="",F{r}=""),"",F{r}-E{r})', d['유형'], d['일자'], x['비고'], ', '.join(x['근거']), None])
    sheets.append(dict(name=SH['div'], head=['초안번호', '지급회사', '수취회사', '지급 총액', '지급회사 장부 수취액', '수취회사 배당금수익', '차이', '유형', '배당일',
                                              '비고', '근거 전표', '확인'], rows=drows, money=(3, 4, 5, 6), dates=(8,), keyin=(11,), review_col=7,
                       review_values=('금액 차이', '원천세 차이', '수취회사 장부만 있음', '지급회사 장부만 있음')))
    crows = []
    for i, x in enumerate(cf_rows):
        r = x['r']
        crows.append([f'D{i + 1:04d}', r['회사'], r['상대'], r['활동'], r['항목'], r['항목근거'], r['금액'], r['출처'], r['판정'], x['비고'],
                      ', '.join(r['근거']), None])
    sheets.append(dict(name=SH['cf'], head=['초안번호', '회사', '상대회사', '활동', 'CF 항목', '항목 근거', '제거액', '근거 종류', '상대 장부 짝', '비고', '근거 전표', '확인'],
                       rows=crows, money=(6,), keyin=(11,), review_col=5, review_values=('기본 이름',)))
    trows = [[i + 1, t['회사'], t['상대'], t['일자'], t['전표'], t['금액'], t['성격'], t['유형'], t['문구'], t['처리'] or None, t['키']]
             for i, t in enumerate(tcands)]
    sheets.append(dict(name=SH['tim'], head=['번호', '회사', '상대회사', '일자', '전표', '금액', '성격', '추정 유형', '여쭐 내용', '처리 회사', '키'],
                       rows=trows, money=(5,), dates=(3,), keyin=(9,), widths=[6, 8, 10, 12, 22, 16, 10, 12, 90, 10, 30]))
    sheets.append(dict(name=SH['tp'], head=['회사', '상대회사', '일자', '전표', '금액', '성격', '짝 일자', '짝 전표', '짝 금액', '판정'],
                       rows=[[p['회사'], p['상대'], p['일자'], p['전표'], p['금액'], p['성격'], p['짝일자'], p['짝전표'], p['짝금액'], p['판정']] for p in tpairs],
                       money=(4, 8), dates=(2, 6)))
    sheets.append(dict(name=SH['cash'], head=['회사', '상대회사', '일자', '전표', '현금 증감', '상대 계정 범주', '구분', '판정', '짝'],
                       rows=[[e['회사'], e['상대'], e['일자'], e['전표'], e['금액'], e['범주'], {'cf': '투자·재무·이자', '운전자본': '운전자본(잔액 증감으로)',
                                                                                    '배당': '배당(자동 제거)'}.get(e['구분'], '기타'), e['판정'], e['짝']]
                             for e in cev], money=(4,), dates=(2,), review_col=7, review_values=('상대 장부에서 찾지 못함',)))
    agg = {}
    for x in cands:
        k = (x.co, x.tgt, x.ln.acct_name, x.ln.party_name)
        a = agg.setdefault(k, [0, 0, 0, []])
        a[0] += 1
        a[1] += x.ln.debit
        a[2] += x.ln.credit
        if len(a[3]) < 4:
            a[3].append(x.ln.ref())
    sheets.append(dict(name=SH['cand'], head=['회사', '상대 후보', '계정', '거래처명', '줄수', '차변', '대변', '근거 전표'],
                       rows=[[k[0], k[1], k[2], k[3], v[0], v[1], v[2], ', '.join(v[3])] for k, v in agg.items()], money=(4, 5, 6)))
    if questions:
        sheets.insert(0, dict(name='여쭐 내용', head=['번호', '여쭐 내용'], rows=[[q['번호'], q['문구']] for q in questions], widths=[6, 110]))
    write_book(P['x_ic'], sheets)


@command('ic', '내부 채권채무·수익비용·배당·내부 현금흐름 초안과 양사 대사, 기말 시점차이')
def setup(p):
    p.add_argument('work', help='작업 폴더(parse, party 산출이 있는 곳)')
    p.add_argument('--input', help='입력 폴더(기준일 번호, 허용오차, 잔액 계정, CF 항목, 기존 내부거래 행 비교)')
    p.add_argument('--k', type=int, help='기준일 번호(입력 폴더로 정하지 못할 때)')
    p.add_argument('--tol', type=float, help='허용오차(원). 공란 = 입력 폴더 설정, 없으면 1')
    p.add_argument('--fx-tol', type=float, default=0.03, help='외화 거래 환율 차이로 볼 비율(기본 0.03)')
    p.add_argument('--window', type=int, default=10, help='기말 시점차이로 볼 기말 전 일수(기본 10)')
    p.add_argument('--cash-window', type=int, default=5, help='현금 짝짓기 날짜 범위(기본 ±5일)')
    p.add_argument('--answers', help='답변 JSON {"시점차이": {키: 처리 회사}}')
    p.add_argument('--marks', help='처리 회사 칸을 채운 확인_내부거래.xlsx')


def run(args):
    rep, err, code = make(args.work, args.input, args.k, args.tol, args.fx_tol, args.window, args.cash_window, args.answers, args.marks)
    if err:
        print(err)
        return code
    emit(rep)
    return code


setup.run = run
