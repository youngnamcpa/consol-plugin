# -*- coding: utf-8 -*-
"""지분변동 합성 원천 생성기(원천 스캔 4단계 테스트 공용). _ledger_synth.build 위에 얹고 그 파일은 고치지 않는다.

엔진 입력(spec)의 회사 시트 취득일·처분일과 지분변동 시트 행에서, 기준일 K 회계연도의
  보유회사 장부: 투자주식 취득·추가취득·처분·지배력 상실(잔여지분 대체)·단계취득(이전 보유지분 대체)·증자 참여·감자 대금 수령 전표
  피투자회사 장부: 유상증자·유상감자·자기주식 취득·처분, 무상증자·주식배당·무상감자·결손보전·이익소각 전표
를 만들어 _ledger_synth 분개장(형식 A1, A1D, A2, B1, M)에 섞고, 투자주식 명세(기초·증감·기말)와 주주명부(기초·기말),
신규 종속기업 취득일 시산표를 따로 쓴다. 투자·자본 계정 잔액은 이 전표와 맞게 고쳐 나머지 증감 잡음이 생기지 않게 한다.

  path, truth = build_eq(spec, out_dir, K=None, seed=0, formats=None, statements='both', noise=True, acq_tb=True)
    statements  'both' 명세와 명부, '명세', '명부', None(지분율 전후를 여쭙게 됨)
    noise       목록 밖 회사 출자(출자금), 비슷한 이름 외부 회사 출자, 공정가치금융자산 매입, '가지급금 청산' 적요
  truth
    events      [dict(회사, 일자, 유형, 전, 후, 대가, 현금, 순자산, 변동, 손익계정, 손익, 발행비, 분류, 이전장부, 잔여계정, 잔여금액, 첫, 끝)]
    new         [dict(회사, 일자, 취득대가, 지분율, 구분, 보유, 계정, 뒤이벤트)]   disposals [dict(회사, 일자, 처분대가, 잔여, 청산)]
    acq_eq      {회사: {계정: 금액}}   ext [dict(보유, 이름, 금액)]   similar [dict(보유, 이름)]   names {코드: 이름}   kinds {코드: 구분}
"""
import copy
import datetime as dt
import json
import os
import random
import re
import sys
import zlib
from collections import defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.dirname(HERE))

import _ledger_synth as G  # noqa: E402
from ledger.accounts import classify, CATEGORIES  # noqa: E402

D = dt.date
ASSOC_NAMES = ['오미크론랩', '시그마솔루션', '카파에너지', '람다테크']
EXT_INV = ('오메가랩', '1258600001')
SELLERS = [('개인주주', ''), ('한결투자', '2178612345'), ('누리파트너스', '2198654321')]
FORCE = ('투자주식', '금융자산', '자본금', '자본잉여금', '자본조정', '투자주식처분이익', '투자주식처분손실')
PL_CATS = ('투자주식처분이익', '투자주식처분손실')


def _d(v):
    return D.fromisoformat(str(v)[:10]) if v else None


def period(spec, K=None):
    """_ledger_synth.build 와 같은 기간 규칙. 반환 (K, 시작일, 기준일)."""
    st = spec['설정']
    dates = [st[f'기준일{i}'] for i in range(1, 7) if st.get(f'기준일{i}')]
    K = K or len(dates)
    end = _d(dates[K - 1])
    start = (_d(dates[K - 2]) + dt.timedelta(days=1)) if K >= 2 else D(end.year, 1, 1)
    if (end - start).days > 400 or (end - start).days < 20:
        start = D(end.year, 1, 1) if end.month == 12 else D(end.year - 1, end.month, end.day) + dt.timedelta(days=1)
    return K, start, end


def gcat(acct):
    """계정 범주(처분손익 계정은 이름에 투자가 있어도 처분손익)."""
    if re.search(r'처분(이익|손실|손익)', str(acct)):
        return '투자주식처분손실' if '손실' in str(acct) else '투자주식처분이익'
    return classify(acct)[0]


def _typ_of(acct):
    cat = gcat(acct)
    g = CATEGORIES.get(cat, ('자산',))[0]
    if g == '자본':
        return '자본-이익잉여금' if cat == '이익잉여금' else ('자본-OCI누계' if cat == '기타포괄손익누계액' else '자본-기타')
    return g


def build_eq(spec, out_dir, K=None, seed=0, formats=None, statements='both', noise=True, acq_tb=True):
    sp = copy.deepcopy(spec)
    r = random.Random(seed * 31 + 7)
    K, start, end = period(sp, K)
    ndates = len([1 for i in range(1, 7) if sp['설정'].get(f'기준일{i}')])
    inp = lambda d: d is not None and start <= d <= end  # noqa: E731
    rows = sp['회사']
    byc = {row[0]: row for row in rows}
    codes = [row[0] for row in rows if row[2] in ('지배', '종속')]
    names = {c: G.NAMES[i % len(G.NAMES)][0] for i, c in enumerate(codes)}
    brns = {c: G._brn(i) for i, c in enumerate(codes)}
    for j, row in enumerate([x for x in rows if x[2] not in ('지배', '종속')]):
        names[row[0]] = ASSOC_NAMES[j % len(ASSOC_NAMES)]
        brns[row[0]] = f'{400 + j:03d}81{70000 + j * 13:05d}'
    variant = {c: ('alt' if i % 2 == 1 else 'std') for i, c in enumerate(codes)}
    fmts = {c: tuple((formats or {}).get(c) or (G.FORMATS[i % len(G.FORMATS)], 'D1' if i % 2 == 0 else 'D2')) for i, c in enumerate(codes)}
    parent = next(row[0] for row in rows if row[2] == '지배')
    owner = {o[1]: o[0] for o in sp.get('소유관계') or []}
    holder = lambda c: owner.get(c, parent)  # noqa: E731
    acct_rows = defaultdict(dict)
    for row in sp.get('잔액') or []:
        acct_rows[row[0]][row[1]] = row

    def find_acct(co, pred, default):
        return next((a for a in acct_rows[co] if pred(a)), default)

    def cash(co):
        return '현금' if '현금' in acct_rows[co] else ('보통예금' if '보통예금' in acct_rows[co] else '현금')

    cap = lambda co: find_acct(co, lambda a: classify(a)[0] == '자본금', '자본금')  # noqa: E731
    prem = lambda co: find_acct(co, lambda a: classify(a)[0] == '자본잉여금', '주식발행초과금')  # noqa: E731
    reacct = lambda co: find_acct(co, lambda a: classify(a)[0] == '이익잉여금', '이익잉여금')  # noqa: E731
    V = defaultdict(list)
    moves = defaultdict(int)
    trace = [False]                # 이번 이벤트가 투자·자본 계정에 흔적을 남겼는지

    def pname(t):
        nm = names[t]
        return r.choice([f'㈜{nm}', f'{nm}(주)', f'주식회사 {nm}', nm])

    def P(t=None, ext=None):
        if t:
            return ('XEQ', pname(t), brns.get(t, ''))
        if ext:
            return ('XEQ', ext[0], ext[1])
        return None

    def memo(co, t, what):
        inc = fmts.get(co, ('A1',))[0] in ('A2', 'M') or r.random() < 0.5
        return f'{names[t]} {what}' if (inc and t) else what

    def post(co, d, lines):
        if co not in codes:
            return False
        lines = [x for x in lines if x[1] or x[2]]
        assert sum(x[1] - x[2] for x in lines) == 0, lines
        if not lines:
            return False
        V[co].append((d, lines))
        for a, dr, cr, *_ in lines:
            moves[(co, a)] += dr - cr
            if gcat(a) in FORCE[:5]:
                trace[0] = True
        return True

    def gain_line(ga, g, p, m):
        return (ga, 0, g, p, m) if g >= 0 else (ga, -g, 0, p, m)

    events = sorted([list(e) for e in sp.get('지분변동') or [] if e and e[0]], key=lambda e: str(e[1])[:10])
    for e in events:
        e += [None] * (36 - len(e))
    stepped = {e[0] for e in events if e[2] == '단계취득'}
    lossd = {e[0] for e in events if e[2] == '지배력상실'}
    items = []
    for row in rows:
        if row[2] == '지배':
            continue
        if len(row) > 7 and row[7]:
            items.append((_d(row[7]), 0, 'ACQ', row))
        if len(row) > 10 and row[10]:
            items.append((_d(row[10]), 2, 'DISP', row))
    for e in events:
        items.append((_d(e[1]), 1, 'EV', e))
    items = [x for x in items if x[0] is not None]
    items.sort(key=lambda x: (x[0], x[1]))
    book, pct = defaultdict(int), defaultdict(float)
    for e in events:
        if e[2] == '단계취득':
            pct[e[0]] = float(e[3] or 0)
            book[e[0]] = int(e[15]) if e[15] is not None else int((byc[e[0]][8] or 0) - int(e[5] or 0))
    at_start = {}
    truth = dict(events=[], new=[], disposals=[], acq_eq={}, ext=[], similar=[], liq=[], 기간=(start.isoformat(), end.isoformat()),
                 names=dict(names), kinds={row[0]: row[2] for row in rows}, formats=fmts, parent=parent)
    inc_by = defaultdict(int)
    dec_by = defaultdict(int)

    def snap():
        for c in byc:
            at_start.setdefault(c, (pct[c], book[c]))

    at_end = {}
    for d, _o, what, x in items:
        if d >= start and not at_start:
            snap()
        if d > end and not at_end:
            at_end.update({c: (pct[c], book[c]) for c in byc})
        S = x[0]
        H = holder(S)
        inv = (byc[S][6] if len(byc[S]) > 6 and byc[S][6] else None) or ('종속기업투자' if byc[S][2] == '종속' else '관계기업투자')
        cH = cash(H)
        live = inp(d)
        if what == 'ACQ':
            if S in stepped:
                continue
            cost = int(x[8] or 0) if len(x) > 8 else 0
            book[S], pct[S] = cost, float(x[5] or 0)
            if live and cost:
                sel = r.choice(SELLERS)
                if post(H, d, [(inv, cost, 0, P(S), memo(H, S, '주식 취득')), (cH, 0, cost, P(ext=sel), memo(H, S, '주식 취득'))]):
                    inc_by[S] += cost
                    truth['new'].append(dict(회사=S, 일자=d.isoformat(), 취득대가=cost, 지분율=float(x[5] or 0), 구분=x[2], 보유=H, 계정=inv))
            continue
        if what == 'DISP':
            if S in lossd:
                continue
            C = int(x[11] or 0)
            bk = book[S]
            liq = '청산' in str(x[17] or '') if len(x) > 17 else False
            m = memo(H, S, '청산 잔여재산 분배' if liq else '주식 매각')
            if live:
                g = C - bk
                lines = [(cH, C, 0, P(ext=r.choice(SELLERS)) if not liq else P(S), m), (inv, 0, bk, P(S), m)]
                if g:
                    lines.append(gain_line('종속기업투자처분이익', g, P(S), m))
                post(H, d, lines)
                dec_by[S] += bk
                truth['disposals'].append(dict(회사=S, 일자=d.isoformat(), 처분대가=C, 잔여=float(x[18] or 0) if len(x) > 18 else 0.0, 청산=liq))
            book[S], pct[S] = 0, float(x[18] or 0) if len(x) > 18 else 0.0
            continue
        e = x
        typ = e[2]
        trace[0] = False
        p0, p1 = (float(e[3]) if e[3] is not None else None), (float(e[4]) if e[4] is not None else None)
        C = int(e[5] or 0)
        Kv = int(e[7] or 0)
        cS = cash(S)
        T = dict(회사=S, 일자=d.isoformat(), 유형=typ, 전=p0, 후=p1, 대가=C, 현금=e[6] or 'Y', 순자산=None, 변동=None, 손익계정=None, 손익=None,
                 발행비=e[33], 분류=None, 이전장부=None, 잔여계정=None, 잔여금액=None)
        counter = cH if (e[6] or 'Y') != 'N' else '공정가치금융자산'
        if typ == '추가취득':
            post(H, d, [(inv, C, 0, P(S), memo(H, S, '주식 추가 취득')), (counter, 0, C, P(ext=r.choice(SELLERS)), memo(H, S, '주식 추가 취득'))]) if live else None
            T.update(변동=C)
            book[S] += C
        elif typ == '일부처분':
            dinv = int(e[10]) if e[10] is not None else -int(round(book[S] * (p0 - p1) / p0))
            g = C + dinv
            ga = e[11] or '종속기업투자처분이익'
            m = memo(H, S, '주식 일부 매각')
            if live:
                lines = [(counter, C, 0, P(ext=r.choice(SELLERS)), m), (inv, 0, -dinv, P(S), m)]
                if g:
                    lines.append(gain_line(ga, g, P(S), m))
                post(H, d, lines)
            T.update(변동=dinv, 손익계정=ga if g else None, 손익=g if g else None)
            book[S] += dinv
        elif typ in ('유상증자', '자기주식처분'):
            if live and Kv:
                if typ == '유상증자':
                    cost = int(e[33] or 0)
                    k1 = Kv if (r.random() < 0.5 and not cost) else (Kv // 2 // 1000 * 1000 or Kv)
                    m = '유상증자' if r.random() < 0.7 else '자본 거래'
                    lines = [(cS, Kv, 0, P(H) if C else None, m), (cap(S), 0, k1, P(H) if C else None, m), (prem(S), 0, Kv + cost - k1, None, m)]
                    if cost:
                        lines.append((prem(S), cost, 0, None, '신주발행비'))
                    post(S, d, lines)
                else:
                    m = '자기주식 처분' if r.random() < 0.7 else '자본 거래'
                    post(S, d, [(cS, Kv, 0, P(H) if C else None, m), ('자기주식', 0, Kv, None, m)])
            if live and C:
                dH = max(start, d - dt.timedelta(days=r.choice([0, 0, 3]))) if S in codes else d
                m = memo(H, S, '유상증자 참여' if typ == '유상증자' else '자기주식 매입')
                if counter == cH:
                    post(H, dH, [(inv, C, 0, P(S), m), (cH, 0, C, P(S), m)])
                else:
                    post(H, dH, [(inv, C, 0, P(S), m), (counter, 0, C, None, '현물 납입')])
            T.update(순자산=Kv, 변동=C if C else None)
            book[S] += C
        elif typ in ('유상감자', '자기주식취득'):
            if live and Kv:
                if typ == '유상감자':
                    m = '유상감자' if r.random() < 0.7 else '자본 거래'
                    post(S, d, [(cap(S), Kv, 0, None, m), (cS, 0, Kv, P(H) if C else None, m)])
                else:
                    m = '자기주식 취득' if r.random() < 0.7 else '자본 거래'
                    lines = [('자기주식', Kv, 0, None, m)]
                    if C and C <= Kv:
                        lines += [(cS, 0, C, P(H), m), (cS, 0, Kv - C, P(ext=r.choice(SELLERS)), m)]
                    else:
                        lines += [(cS, 0, Kv, P(ext=r.choice(SELLERS)), m)]
                    post(S, d, lines)
            dinv = None
            if C:
                dinv = int(e[10]) if e[10] is not None else -C
                g = C + dinv
                ga = e[11] or '종속기업투자처분이익'
                m = memo(H, S, '유상감자 대금 수령' if typ == '유상감자' else '주식 매각(자기주식 취득)')
                if live:
                    lines = [(cH, C, 0, P(S), m), (inv, 0, -dinv, P(S), m)]
                    if g:
                        lines.append(gain_line(ga, g, P(S), m))
                    post(H, d, lines)
                T.update(손익계정=ga if g else None, 손익=g if g else None)
                book[S] += dinv
            T.update(순자산=Kv, 변동=dinv)
        elif typ == '단계취득':
            prev = int(e[15]) if e[15] is not None else int((byc[S][8] or 0) - C)
            cls = e[13] or '관계기업'
            pa = '관계기업투자' if cls in ('관계기업', '공동기업') else ('기타포괄손익-공정가치측정금융자산' if cls == 'FVOCI' else '당기손익-공정가치측정금융자산')
            if live:
                m = memo(H, S, '주식 추가 취득(지배력 획득)')
                lines = [(inv, prev + C, 0, P(S), m), (pa, 0, prev, P(S), m)]
                if C:
                    lines.append((cH, 0, C, P(ext=r.choice(SELLERS)), m))
                post(H, d, lines)
                truth['new'].append(dict(회사=S, 일자=d.isoformat(), 취득대가=prev + C, 지분율=p1, 구분=byc[S][2], 보유=H, 계정=inv, 단계=True))
                inc_by[S] += C
            T.update(변동=prev + C, 분류=cls, 이전장부=prev)
            book[S] = prev + C
        elif typ == '지배력상실':
            bk = book[S]
            ra_amt = int(e[31]) if e[31] is not None else (int(round(bk * p1 / p0)) if p1 else 0)
            ra = e[30] or ('관계기업투자' if (e[26] or '관계기업') in ('관계기업', '공동기업') else '당기손익-공정가치측정금융자산')
            g = C + ra_amt - bk
            m = memo(H, S, '주식 매각(지배력 상실)')
            if live:
                lines = [(cH, C, 0, P(ext=r.choice(SELLERS)), m), (inv, 0, bk, P(S), m)]
                if ra_amt:
                    lines.append((ra, ra_amt, 0, P(S), m))
                if g:
                    lines.append(gain_line(e[11] or '종속기업투자처분이익', g, P(S), m))
                post(H, d, lines)
                truth['disposals'].append(dict(회사=S, 일자=d.isoformat(), 처분대가=C, 잔여=p1 or 0.0, 청산=False))
                dec_by[S] += bk - ra_amt
            T.update(변동=-bk, 잔여계정=ra if ra_amt else None, 잔여금액=ra_amt or None, 손익계정=(e[11] or '종속기업투자처분이익') if g else None,
                     손익=g or None)
            book[S] = ra_amt
        else:          # 무상 자본변동
            amt = Kv or 1000 * r.randint(10, 90)
            dr, cr = {'무상증자': (prem(S), cap(S)), '주식배당': (reacct(S), cap(S)), '무상감자': (cap(S), reacct(S)),
                      '결손보전': (prem(S), reacct(S)), '이익소각': (reacct(S), '자기주식')}.get(typ, (prem(S), cap(S)))
            if live:
                post(S, d, [(dr, amt, 0, None, typ), (cr, 0, amt, None, typ)])
            T.update(순자산=amt)
        T['장부없음'] = S not in codes
        if not trace[0]:
            live = False                  # 투자·자본 계정에 흔적이 없는 이벤트(장부금액 0 인 처분, 장부 없는 회사의 무상 변동)는 정답에서 뺀다
        if live:
            if T['변동'] is not None and T['변동'] > 0 and typ != '단계취득':
                inc_by[S] += T['변동']
            elif T['변동'] is not None and T['변동'] < 0 and typ != '지배력상실':
                dec_by[S] += -T['변동']
            truth['events'].append(T)
        if p1 is not None and typ not in ('무상증자', '주식배당', '무상감자', '결손보전', '이익소각'):
            pct[S] = p1
    snap()
    end_state = at_end or {c: (pct[c], book[c]) for c in byc}
    # 같은 회사 이벤트의 첫·끝 표시와 신규 취득 뒤 이벤트
    evs = defaultdict(list)
    for T in truth['events']:
        evs[T['회사']].append(T)
    for S, ts in evs.items():
        for i, T in enumerate(ts):
            T['첫'], T['끝'] = i == 0, i == len(ts) - 1
    for n in truth['new']:
        n['뒤이벤트'] = any(T['일자'] > n['일자'] and T['유형'] != '단계취득' for T in evs.get(n['회사'], []))
    # 잡음
    if noise:
        dN = start + dt.timedelta(days=40)
        amt = 5_000_000
        post(parent, dN, [('출자금', amt, 0, P(ext=EXT_INV), f'{EXT_INV[0]} 신규 출자'), (cash(parent), 0, amt, P(ext=EXT_INV), f'{EXT_INV[0]} 신규 출자')])
        truth['ext'].append(dict(보유=parent, 이름=EXT_INV[0], 금액=amt))
        subs = [c for c in codes if c != parent]
        if subs:
            sim = names[subs[0]] + '서비스'
            post(parent, dN + dt.timedelta(days=5), [('출자금', 3_000_000, 0, P(ext=(sim, '3150001111')), f'{sim} 출자'),
                                                     (cash(parent), 0, 3_000_000, P(ext=(sim, '3150001111')), f'{sim} 출자')])
            truth['similar'].append(dict(보유=parent, 이름=sim, 대상=subs[0]))
        post(parent, dN + dt.timedelta(days=9), [('공정가치금융자산', 2_000_000, 0, P(ext=('한빛증권', '1168100001')), '상장주식 매입'),
                                                 (cash(parent), 0, 2_000_000, P(ext=('한빛증권', '1168100001')), '상장주식 매입')])
        post(parent, dN + dt.timedelta(days=12), [('가지급금', 1_000_000, 0, None, '가지급금 지급'), (cash(parent), 0, 1_000_000, None, '가지급금 지급')])
        post(parent, dN + dt.timedelta(days=20), [(cash(parent), 1_000_000, 0, None, '가지급금 청산'), ('가지급금', 0, 1_000_000, None, '가지급금 청산')])
    # 잔액 고치기: 투자·자본·처분손익 계정은 이 전표와 맞게(나머지 증감 잡음이 없게)
    need = set(moves) | {(co, cash(co)) for co in codes}
    for co in codes:
        for a in acct_rows[co]:
            if gcat(a) in FORCE:
                need.add((co, a))
    for (co, a) in sorted(need):
        row = acct_rows[co].get(a)
        if row is None:
            typ = _typ_of(a)
            row = [co, a, a, typ] + [0] * ndates
            sp.setdefault('잔액', []).append(row)
            acct_rows[co][a] = row
        while len(row) < 4 + ndates:
            row.append(0)
        if gcat(a) in FORCE:
            sg = G.SIGN.get(row[3], 1)
            base = 0 if (gcat(a) in PL_CATS or K < 2) else int(round(row[4 + K - 2] or 0))
            row[4 + K - 1] = base + sg * moves.get((co, a), 0)
    # _ledger_synth 에 전표를 끼워 넣는다(그 파일의 Book·거래처 칸만 잠시 바꿈)

    class _Book(G.Book):
        def __init__(self, code, idx, fmt, tbfmt, variant_):
            super().__init__(code, idx, fmt, tbfmt, variant_)
            for dd, lines in V.get(code, []):
                self.post(dd, [((G.ALT.get(a, a) if variant_ == 'alt' else a), dr, cr, p, m) for a, dr, cr, p, m in lines])

    orig_book, orig_pc = G.Book, G._party_cols

    def _pc(reg, p):
        if p is not None and p[0] == 'XEQ':
            return f'X{zlib.crc32(p[1].encode("utf-8")) % 10000:04d}', p[1], p[2]
        return orig_pc(reg, p)

    G.Book, G._party_cols = _Book, _pc
    try:
        mp, base_truth = G.build(sp, out_dir, K=K, seed=seed, formats=fmts, timing=False)
    finally:
        G.Book, G._party_cols = orig_book, orig_pc
    man = json.load(open(mp, encoding='utf-8'))
    man['자료'] = [x for x in man['자료'] if x['종류'] not in ('투자주식', '주주명부')]
    # 투자주식 명세(보유회사)와 주주명부(피투자회사)
    held = defaultdict(list)
    for c in byc:
        if c == parent:
            continue
        s0, e0 = at_start.get(c, (0.0, 0)), end_state[c]
        if s0[1] or e0[1] or s0[0] or e0[0] or inc_by[c] or dec_by[c]:
            held[holder(c)].append(c)
    if statements in ('both', '명세'):
        for h, cs in held.items():
            if h not in codes:
                continue
            p = os.path.join(out_dir, f'{h}_투자주식명세.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = '투자주식명세'
            ws.append(['투자주식 명세서'])
            ws.append([f'기준일 : {end.isoformat()}'])
            ws.append([])
            ws.append(['회사명', '기초 주식수', '기초 지분율', '기초 장부금액', '증가', '감소', '기말 주식수', '기말 지분율', '기말 장부금액'])
            for c in cs:
                (p0, b0), (p1, b1) = at_start.get(c, (0.0, 0)), end_state[c]
                ws.append([pname(c), int(round(p0 * 100000)), p0, b0, inc_by[c], dec_by[c], int(round(p1 * 100000)), p1, b1])
            if noise and h == parent:
                ws.append([f'㈜{EXT_INV[0]}', 0, 0, 0, 5_000_000, 0, 15000, 0.15, 5_000_000])
            ws.append(['합계', None, None, None, None, None, None, None, None])
            wb.save(p)
            man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=h, 종류='투자주식', 파일=p))
    if statements in ('both', '명부'):
        for c in codes:
            if c == parent:
                continue
            h = holder(c)
            (p0, _), (p1, _) = at_start.get(c, (0.0, 0)), end_state[c]
            p = os.path.join(out_dir, f'{c}_주주명부.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = '주주명부'
            ws.append(['주주명부'])
            ws.append([])
            ws.append(['주주명', '기초 주식수', '기초 지분율', '기말 주식수', '기말 지분율'])
            ws.append([f'주식회사 {names[h]}', int(round(p0 * 100000)), p0, int(round(p1 * 100000)), p1])
            ws.append(['기타주주', 100000 - int(round(p0 * 100000)), round(1 - p0, 6), 100000 - int(round(p1 * 100000)), round(1 - p1, 6)])
            ws.append(['합계', 100000, 1.0, 100000, 1.0])
            wb.save(p)
            man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=c, 종류='주주명부', 파일=p))
    # 신규 종속기업 취득일 시산표
    acq = defaultdict(list)
    for row in sp.get('취득시 자본') or []:
        acq[row[0]].append((row[1], int(round(row[2] or 0))))
    for n in truth['new']:
        S, dd = n['회사'], _d(n['일자'])
        if n['구분'] != '종속' or S not in codes or not acq.get(S) or dd == end or not acq_tb:
            continue
        p = os.path.join(out_dir, f'{S}_취득일시산표.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '시산표'
        ws.append(['취득일 시산표'])
        ws.append([f'기준일 : {dd.isoformat()}'])
        ws.append(['계정과목', '차변잔액', '대변잔액'])
        tot = 0
        for a, v in acq[S]:
            ws.append([a, -v if v < 0 else None, v if v > 0 else None])
            tot += v
        ws.append(['현금', tot if tot > 0 else None, -tot if tot < 0 else None])
        wb.save(p)
        man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=S, 종류='시산표', 파일=p, 기준일=dd.isoformat()))
        truth['acq_eq'][S] = {a: v for a, v in acq[S] if v}
    path = os.path.join(out_dir, '자료목록.json')
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(man, fh, ensure_ascii=False, indent=1)
    truth['base'] = base_truth
    truth['start_state'] = {c: at_start.get(c) for c in byc}
    truth['end_state'] = end_state
    return path, truth


def answers(truth):
    """party 명령에 줄 착수 답변(Q06 지배·종속, Q07 관계기업)."""
    par = truth['parent']
    subs = [c for c, k in truth['kinds'].items() if k == '종속']
    assoc = [c for c, k in truth['kinds'].items() if k in ('관계기업', '공동기업')]
    return {'Q06': {'지배기업': {'코드': par, '회사명': truth['names'][par]},
                    '종속기업': [{'코드': c, '회사명': truth['names'][c]} for c in subs]},
            'Q07': {'목록': [{'코드': c, '회사명': truth['names'][c], '구분': truth['kinds'][c]} for c in assoc]}}
