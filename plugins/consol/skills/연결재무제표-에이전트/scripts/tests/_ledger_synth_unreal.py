# -*- coding: utf-8 -*-
"""미실현·내부 자산 매매·내부 충당금 합성 원천 생성기(원천 스캔 5단계 테스트 공용). _ledger_synth.build 위에 얹고 그 파일은 고치지 않는다.

엔진 입력(spec)의 기준일 K 회계연도에서
  미실현_재고 행  -> 매입회사 재고 명세(매입처별 기초·기말). 잡음: 외부 매입처, 비슷한 이름 외부 매입처, 기초에만 있는 내부 매입(당기 실현)
  미실현_유형자산 행(기간 안) -> _ledger_synth 가 이미 매각·취득 전표를 만든다. 여기서는 매입회사 유형자산 명세(취득처, 내용연수)만 쓴다
  추가 내부 매매(extra_ppe) -> 판매회사가 기초에 외부에서 산 기계장치·비품·토지·소프트웨어를 같은 상대에게 판다(기계장치와 비품은 같은 날,
                       소프트웨어는 처분손실). 잡음: 같은 날 비슷한 이름 외부 회사·외부 회사에 비품 매각
  이전 내부 매매의 외부 처분(K >= 2) -> spec 미실현_유형자산 에 전기 거래 행을 더하고 매입회사가 당기에 외부로 판다(L17)
  내부 충당금(allow) -> 채권회사가 채무회사 채권에 대손충당금 설정(거래처 칸), 외부 거래처 충당금 잡음, 충당금 거래처별 잔액명세(기초·기말)
를 만든다.

  path, truth = build_un(spec, out_dir, K=None, seed=0, formats=None, schedules=True, noise=True, extra_ppe=True, allow=True, life_unit='년')
  truth
    inv    [dict(판매, 매입, 금액, 이익률)]            ppe [dict(판매, 매입, 일자, 대금, 장부, 내용연수, 자산계정, 손익계정, 비상각)]
    ext    [dict(거래번호, 매입, 처분일)]               allow [dict(채권, 채무, 기말, 기초, 계정, 비용계정)]
    base   _ledger_synth truth(companies 등)           spec  고친 spec(입력 폴더를 만들 때 쓴다)
"""
import copy
import datetime as dt
import json
import os
import random
import sys
import zlib
from collections import defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.dirname(HERE))

import _ledger_synth as G  # noqa: E402
from _ledger_synth_equity import period, _typ_of  # noqa: E402

D = dt.date
NEW_ASSETS = [('기계장치', 60), ('비품', 36), ('토지', 0), ('소프트웨어', 60)]


def _variant(r, nm):
    return r.choice([f'㈜{nm}', f'{nm}(주)', f'주식회사 {nm}', nm])


def build_un(spec, out_dir, K=None, seed=0, formats=None, schedules=True, noise=True, extra_ppe=True, allow=True, life_unit='년'):
    sp = copy.deepcopy(spec)
    r = random.Random(seed * 53 + 11)
    K, start, end = period(sp, K)
    ndates = len([1 for i in range(1, 7) if sp['설정'].get(f'기준일{i}')])
    rows = sp['회사']
    codes = [row[0] for row in rows if row[2] in ('지배', '종속')]
    names = {c: G.NAMES[i % len(G.NAMES)][0] for i, c in enumerate(codes)}
    brns = {c: G._brn(i) for i, c in enumerate(codes)}
    fmts = {c: tuple((formats or {}).get(c) or (G.FORMATS[i % len(G.FORMATS)], 'D1' if i % 2 == 0 else 'D2')) for i, c in enumerate(codes)}
    acct_rows = defaultdict(dict)
    for row in sp.get('잔액') or []:
        acct_rows[row[0]][row[1]] = row
    V = defaultdict(list)
    moves = defaultdict(int)

    def cash(co):
        return '현금' if '현금' in acct_rows[co] else ('보통예금' if '보통예금' in acct_rows[co] else '현금')

    def P(t=None, ext=None):
        if t:
            return ('XUN', _variant(r, names[t]), brns[t])
        return ('XUN', ext[0], ext[1])

    def memo(co, t, what):
        inc = fmts[co][0] in ('A2', 'M') or r.random() < 0.5
        return f'{names[t]} {what}' if (inc and t) else what

    def post(co, d, lines):
        lines = [x for x in lines if x[1] or x[2]]
        assert sum(x[1] - x[2] for x in lines) == 0, lines
        V[co].append((d, lines))
        for a, dr, cr, *_ in lines:
            moves[(co, a)] += dr - cr

    truth = dict(inv=[], ppe=[], ext=[], allow=[], 기간=(start.isoformat(), end.isoformat()), names=names)
    mid = start + (end - start) // 2
    # ---- 미실현 재고(spec 행) ----
    inv_rows = [x for x in sp.get('미실현_재고') or [] if x and x[0] == K and x[1] in codes and x[2] in codes and x[1] != x[2]]
    agg = defaultdict(lambda: [0, None])
    for x in inv_rows:
        a = agg[(x[1], x[2])]
        a[0] += int(round(x[3] or 0))
        a[1] = x[4]
    for (s, b), (amt, m) in agg.items():
        if amt:
            truth['inv'].append(dict(판매=s, 매입=b, 금액=amt, 이익률=m))
    # ---- 미실현 유형자산(spec 기간 안 행: _ledger_synth 가 전표를 만든다) ----
    sched_ppe = defaultdict(list)       # 매입회사 -> [dict(자산명, 계정, 취득일, 취득처, 취득가, 내용연수, 상각개시, 처분일)]
    for x in sp.get('미실현_유형자산') or []:
        if not x or not x[1]:
            continue
        d = D.fromisoformat(str(x[1])[:10])
        if not (start <= d <= end):
            continue
        s, b = x[2], x[3]
        gain_a = x[10] if len(x) > 10 and x[10] else '유형자산처분이익'
        if s not in codes or b not in codes or '유형자산' not in acct_rows[s] or '유형자산' not in acct_rows[b] or gain_a not in acct_rows[s]:
            continue
        life = int(x[6] or 0)
        truth['ppe'].append(dict(판매=s, 매입=b, 일자=d.isoformat(), 대금=int(x[4]), 장부=int(x[5]), 내용연수=life, 자산계정='유형자산', 손익계정=gain_a,
                                 비상각=not life, 거래번호=str(x[0])))
        sched_ppe[b].append(dict(자산명='설비', 계정='유형자산', 취득일=d, 취득처=s, 취득가=int(x[4]), 내용연수=life or None, 상각개시=d, 처분일=None))
    # ---- 추가 내부 매매 ----
    if extra_ppe and len(codes) >= 2:
        s, b = r.sample(codes, 2)
        cs, cb = cash(s), cash(b)
        d0 = start + dt.timedelta(days=3)
        d1 = start + dt.timedelta(days=min(150, (end - start).days // 2))
        d2 = d1 + dt.timedelta(days=20)
        d3 = d1 + dt.timedelta(days=45)
        vendor = ('다솜기계', '2108650011')
        gain_a = '유형자산처분이익'
        for i, (nm, life) in enumerate(NEW_ASSETS):
            cost = 1000 * r.randint(20000, 90000)
            acc = (cost * r.choice([2, 3, 4]) // 10) // 1000 * 1000 if life and nm != '소프트웨어' else 0
            if nm == '소프트웨어':
                gain = -1000 * r.randint(1000, 5000)
            elif nm == '토지':
                gain = 1000 * r.randint(5000, 20000)
            else:
                gain = 1000 * r.randint(500, 8000)
            book = cost - acc
            price = book + gain
            dd = d1 if nm in ('기계장치', '비품') else (d2 if nm == '토지' else d3)
            post(s, d0, [(nm, cost, 0, P(ext=vendor), f'{nm} 구입'), (cs, 0, cost, P(ext=vendor), f'{nm} 구입')])
            if acc:
                post(s, d0 + dt.timedelta(days=30), [('감가상각비', acc, 0, None, '감가상각'), ('감가상각누계액', 0, acc, None, '감가상각')])
            ga = gain_a if gain >= 0 else ('무형자산처분손실' if nm == '소프트웨어' else '유형자산처분손실')
            m = memo(s, b, f'{nm} 매각')
            lines = [(cs, price, 0, P(b), m), (nm, 0, cost, P(b), m)]
            if acc:
                lines.append(('감가상각누계액', acc, 0, None, m))
            lines.append((ga, 0, gain, P(b), m) if gain >= 0 else (ga, -gain, 0, P(b), m))
            post(s, dd, lines)
            mb = memo(b, s, f'{nm} 매입')
            post(b, dd, [(nm, price, 0, P(s), mb), (cb, 0, price, P(s), mb)])
            truth['ppe'].append(dict(판매=s, 매입=b, 일자=dd.isoformat(), 대금=price, 장부=book, 내용연수=life, 자산계정=nm, 손익계정=ga, 비상각=not life))
            dep = dd if nm != '비품' else D(dd.year + (dd.month == 12), dd.month % 12 + 1, 1)
            sched_ppe[b].append(dict(자산명=f'{nm} {i + 1}호', 계정=nm, 취득일=dd, 취득처=s, 취득가=price, 내용연수=life or None, 상각개시=dep, 처분일=None))
        if noise:
            # 같은 날 비슷한 이름 외부 회사와 외부 회사에 비품 매각(내부가 아님)
            for buyer_ext in ((names[b] + '산업개발', '3068991234'), ('한결물류', '2028650000')):
                cost = 1000 * r.randint(3000, 9000)
                g = 1000 * r.randint(100, 900)
                post(s, d0, [('비품', cost, 0, P(ext=vendor), '비품 구입'), (cs, 0, cost, P(ext=vendor), '비품 구입')])
                post(s, d1, [(cs, cost + g, 0, P(ext=buyer_ext), '비품 매각'), ('비품', 0, cost, P(ext=buyer_ext), '비품 매각'),
                             (gain_a, 0, g, P(ext=buyer_ext), '비품 매각')])
            sched_ppe[b].append(dict(자산명='차량', 계정='차량운반구', 취득일=d2, 취득처='누리유통', 취득가=1000 * r.randint(5000, 9000), 내용연수=60,
                                     상각개시=d2, 처분일=None))
    # ---- 이전 내부 매매의 외부 처분(L17) ----
    if extra_ppe and K >= 2 and len(codes) >= 2:
        s, b = r.sample(codes, 2)
        if '유형자산' in acct_rows[b]:
            prev_d = start - dt.timedelta(days=200)
            price = 1000 * r.randint(10000, 40000)
            bv = price - 1000 * r.randint(1000, 5000)
            sp.setdefault('미실현_유형자산', []).append(['TPREV', prev_d.isoformat(), s, b, price, bv, 60, '유형자산', '유형자산', '감가상각비',
                                                      '유형자산처분이익', '전기 내부 설비 매각', None])
            dx = end - dt.timedelta(days=40)
            ext_buyer = ('은하통상', '2118650777')
            g = 1000 * r.randint(100, 900)
            ga = '유형자산처분이익'
            post(b, dx, [(cash(b), price + g, 0, P(ext=ext_buyer), '설비 매각'), ('유형자산', 0, price, P(ext=ext_buyer), '설비 매각'),
                         (ga, 0, g, P(ext=ext_buyer), '설비 매각')])
            truth['ext'].append(dict(거래번호='TPREV', 매입=b, 처분일=dx.isoformat()))
            sched_ppe[b].append(dict(자산명='전기 설비', 계정='유형자산', 취득일=prev_d, 취득처=s, 취득가=price, 내용연수=60, 상각개시=prev_d, 처분일=dx))
    # ---- 내부 충당금 ----
    allow_files = []
    if allow:
        cands = [x for x in sp.get('채권채무') or [] if x and x[0] == K and x[1] in codes and x[4] in codes and x[1] != x[4] and (x[3] or 0) > 0]
        if cands:
            row = cands[0]
            c, dbt = row[1], row[4]
            X = (int(row[3]) * r.choice([5, 10, 20]) // 100) // 1000 * 1000 or 1000
            O = (1000 * r.randint(100, 900)) if K >= 2 else 0
            Y = 1000 * r.randint(200, 900)
            Oe = (1000 * r.randint(100, 900)) if K >= 2 else 0
            ext_p = ('하늘식품', '2148650333')
            m = memo(c, dbt, '대손충당금 설정')
            post(c, mid, [('대손상각비', X, 0, P(dbt), m), ('대손충당금', 0, X, P(dbt), m)])
            post(c, mid + dt.timedelta(days=1), [('대손상각비', Y, 0, P(ext=ext_p), '대손충당금 설정'), ('대손충당금', 0, Y, P(ext=ext_p), '대손충당금 설정')])
            for a, typ, vk1, vk in (('대손충당금', '자산', -(O + Oe), None), ('대손상각비', '비용', 0, None)):
                rw = acct_rows[c].get(a)
                if rw is None:
                    rw = [c, a, a, typ] + [0] * ndates
                    sp.setdefault('잔액', []).append(rw)
                    acct_rows[c][a] = rw
                if K >= 2 and a == '대손충당금':
                    rw[4 + K - 2] = vk1
            truth['allow'].append(dict(채권=c, 채무=dbt, 기말=O + X, 기초=O, 계정='대손충당금', 비용계정='대손상각비'))
            allow_files.append((c, dbt, O, X, Oe, Y, ext_p))
    # ---- 잔액 고치기: 새 계정은 이 전표와 맞게, 충당금 기말 ----
    for (co, a), mv in sorted(moves.items()):
        rw = acct_rows[co].get(a)
        if rw is None:
            typ = _typ_of(a)
            rw = [co, a, a, typ] + [0] * ndates
            sp.setdefault('잔액', []).append(rw)
            acct_rows[co][a] = rw
            sg = G.SIGN.get(typ, 1)
            rw[4 + K - 1] = sg * mv
        elif a in ('대손충당금', '대손상각비') or a in dict(NEW_ASSETS) or a in ('유형자산처분손실', '무형자산처분손실'):
            sg = G.SIGN.get(rw[3], 1)
            base = int(round(rw[4 + K - 2] or 0)) if (K >= 2 and rw[3] not in ('수익', '비용')) else 0
            rw[4 + K - 1] = base + sg * mv

    class _Book(G.Book):
        def __init__(self, code, idx, fmt, tbfmt, variant_):
            super().__init__(code, idx, fmt, tbfmt, variant_)
            for dd, lines in V.get(code, []):
                self.post(dd, [((G.ALT.get(a, a) if variant_ == 'alt' else a), dr, cr, p, m_) for a, dr, cr, p, m_ in lines])

    orig_book, orig_pc = G.Book, G._party_cols

    def _pc(reg, p):
        if p is not None and p[0] == 'XUN':
            return f'U{zlib.crc32(p[1].encode("utf-8")) % 10000:04d}', p[1], p[2]
        return orig_pc(reg, p)

    G.Book, G._party_cols = _Book, _pc
    try:
        mp, base = G.build(sp, out_dir, K=K, seed=seed, formats=fmts, timing=False)
    finally:
        G.Book, G._party_cols = orig_book, orig_pc
    man = json.load(open(mp, encoding='utf-8'))
    # ---- 재고 명세(매입회사) ----
    if schedules:
        buyers = sorted({t['매입'] for t in truth['inv']} | {x[4] for x in sp.get('수익비용') or [] if x and x[0] == K and x[1] in codes and x[4] in codes})
        for b in buyers:
            if b not in codes:
                continue
            p = os.path.join(out_dir, f'{b}_재고명세.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = '재고명세'
            ws.append(['재고자산 명세서'])
            ws.append([f'기준일 : {end.isoformat()}'])
            ws.append([])
            ws.append(['품목', '매입처', '계정', '기초금액', '기말금액'])
            n = 0
            for t in [t for t in truth['inv'] if t['매입'] == b]:
                parts = [t['금액']] if t['금액'] < 2000 or r.random() < 0.5 else [t['금액'] // 2 // 1000 * 1000, t['금액'] - t['금액'] // 2 // 1000 * 1000]
                for amt in parts:
                    n += 1
                    ws.append([f'상품 {n:02d}', _variant(r, names[t['판매']]), '재고자산', None, amt])
            if noise:
                others = [c for c in codes if c != b]
                ws.append(['상품 외부 01', r.choice(G.EXTERNAL), '재고자산', 1000 * r.randint(100, 900), 1000 * r.randint(1000, 5000)])
                if others:
                    o = r.choice(others)
                    ws.append(['상품 비슷 01', names[o] + '서비스', '재고자산', None, 1000 * r.randint(100, 900)])
                    ws.append(['상품 전기 01', _variant(r, names[o]), '재고자산', 1000 * r.randint(100, 900), 0])
            ws.append(['합계', None, None, None, None])
            wb.save(p)
            man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=b, 종류='재고명세', 파일=p))
        # ---- 유형자산 명세(매입회사) ----
        for b, items in sched_ppe.items():
            p = os.path.join(out_dir, f'{b}_유형자산명세.xlsx')
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = '유형자산명세'
            ws.append(['유형자산 명세서'])
            ws.append([])
            lab = '내용연수(년)' if life_unit == '년' else '내용연수(월)'
            ws.append(['자산명', '계정', '취득일', '취득처', '취득가액', lab, '상각개시일', '처분일'])
            for it in items:
                src = it['취득처']
                src_nm = _variant(r, names[src]) if src in names else src
                lf = it['내용연수']
                lfv = None if not lf else (lf / 12 if life_unit == '년' else lf)
                if isinstance(lfv, float) and lfv == int(lfv):
                    lfv = int(lfv)
                ws.append([it['자산명'], it['계정'], it['취득일'], src_nm, it['취득가'], lfv, it['상각개시'], it['처분일']])
            wb.save(p)
            man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=b, 종류='유형자산명세', 파일=p))
    # ---- 충당금 거래처별 잔액명세(채권회사) ----
    for c, dbt, O, X, Oe, Y, ext_p in allow_files:
        p = os.path.join(out_dir, f'{c}_대손충당금명세.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '대손충당금'
        ws.append(['대손충당금 거래처별 잔액명세서'])
        ws.append([f'기준일 : {end.isoformat()}'])
        ws.append([])
        ws.append(['거래처', '전기이월', '차변', '대변', '잔액'])
        tot = int(round(-(base['tb'][c].get('대손충당금', (0, 0))[1]))) if '대손충당금' in base['tb'][c] else O + X + Oe + Y
        ws.append([_variant(r, names[dbt]), O, None, X, O + X])
        ws.append([ext_p[0], Oe, None, Y, Oe + Y])
        if tot - (O + X + Oe + Y):
            ws.append(['기타', None, None, None, tot - (O + X + Oe + Y)])
        ws.append(['합계', None, None, None, tot])
        wb.save(p)
        man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=c, 종류='거래처잔액', 계정='대손충당금', 파일=p))
    with open(mp, 'w', encoding='utf-8') as fh:
        json.dump(man, fh, ensure_ascii=False, indent=1)
    truth['base'] = base
    truth['spec'] = sp
    return mp, truth


def answers(truth):
    """party 명령에 줄 착수 답변(Q06 지배·종속)."""
    cos = truth['base']['companies']
    par = next(c for c, v in cos.items() if v['구분'] == '지배')
    return {'Q06': {'지배기업': {'코드': par, '회사명': cos[par]['이름']},
                    '종속기업': [{'코드': c, '회사명': v['이름']} for c, v in cos.items() if c != par]}}


def margins(truth):
    """unreal 답변: 미실현 재고 이익률(정답)."""
    return {f"이익률|{t['판매']}|{t['매입']}": t['이익률'] for t in truth['inv']}
