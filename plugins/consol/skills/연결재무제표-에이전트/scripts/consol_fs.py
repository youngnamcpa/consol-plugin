# -*- coding: utf-8 -*-
"""공시 연결재무제표: 재무상태표, 손익계산서, 포괄손익계산서, 자본변동표 와 롤포워드(비지배지분, 환산차이).

  - 재무상태표는 마감후: 이익잉여금 = 연결 마감전 이익잉여금 + 당기순이익 (비지배 몫은 조정분개에서 이미 비지배지분으로 대체)
  - 비지배지분은 자본에 따로 표시하고, 당기순이익과 총포괄손익은 지배·비지배로 귀속한다 (제1110호 문단 22, B94)
"""
import consol_acq
import consol_pref
import consol_structure
from consol_common import PL, EQUITY, r0
from consol_model import PL_CLASS_DEFAULT

PL_ORDER = ['매출액', '매출원가', '판매비와관리비', '기타수익', '기타비용', '기타손익', '염가매수차익', '금융수익', '금융비용', '지분법손익', '법인세비용']
PL_EXPENSE = ('매출원가', '판매비와관리비', '기타비용', '금융비용', '법인세비용')
BS_ORDER = ['유동자산', '비유동자산', '유동부채', '비유동부채']


def pl_class(m, disc, typ):
    if disc in m.disc_cls and m.disc_cls[disc]['cls']:
        return m.disc_cls[disc]['cls']
    for key, cls in PL_CLASS_DEFAULT:
        if key in disc:
            return cls
    return '기타수익' if typ == '수익' else '기타비용'


def disc_order(m, accts):
    out = []
    for a in accts:
        d = m.acc[a]['disc']
        if d not in out:
            out.append(d)
    return sorted(out, key=lambda d: (m.disc_cls.get(d, {}).get('order', 10_000), out.index(d)))


def statements(m, P, cons, opening_eq, parent_open):
    """기준일 하나의 공시 재무제표. opening_eq: {공시계정: 정상잔액, '비지배지분': 금액} 또는 None(역산)."""
    A = m.A
    ni = -sum(v for a, v in cons.items() if m.acc[a]['type'] in PL)
    cur = [e for e in P.E if e['sec'] in ('당기', '취득시점', '처분')]
    nci_ni = -sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'NI')
    nci_oci = -sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'OCI')
    nci_div = sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'DIV')
    nci_acq = -sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e['sec'] == '취득시점')
    nci_disp = sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'DISP')
    # 지배력 유지 지분변동(consol_events): 비지배지분 조정과 OCI 재귀속은 자본거래(포괄손익 아님)
    nci_eqtx = -sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'EQTX')
    has_eqtx = any(e['kind'] == '지분변동' for e in cur)
    own_ni = ni - nci_ni
    # ---------------- 재무상태표 (마감후)
    accts = [a for a in m.acc_order if a in cons]
    bs = []
    for sec, types in (('자산', ('자산',)), ('부채', ('부채',)), ('자본', EQUITY)):
        for d in disc_order(m, [a for a in accts if m.acc[a]['type'] in types and a != A['NCI']]):
            v = sum(cons[a] for a in accts if m.acc[a]['disc'] == d and m.acc[a]['type'] in types and a != A['NCI'])
            v = v if sec == '자산' else -v
            if sec == '자본' and d == m.acc[A['RE']]['disc']:
                v += ni
            cls = m.disc_cls.get(d, {}).get('cls', '')
            bs.append(dict(sec=sec, disc=d, cls=cls, amt=v))
    nci_bal = -cons.get(A['NCI'], 0)
    bs.append(dict(sec='자본', disc=m.acc[A['NCI']]['disc'], cls='비지배지분', amt=nci_bal, nci=True))
    if A['RE'] not in cons:
        bs.append(dict(sec='자본', disc=m.acc[A['RE']]['disc'], cls='', amt=ni))
    tot = {s: sum(x['amt'] for x in bs if x['sec'] == s) for s in ('자산', '부채', '자본')}
    # ---------------- 손익계산서
    pl = {}
    for a in accts:
        t = m.acc[a]['type']
        if t not in PL:
            continue
        d = m.acc[a]['disc']
        cls = pl_class(m, d, t)
        pl.setdefault(cls, {}).setdefault(d, 0)
        pl[cls][d] += -cons[a]           # 이익 + 부호
    plines = []
    for cls in PL_ORDER + sorted(c for c in pl if c not in PL_ORDER):
        if cls not in pl:
            continue
        for d, v in pl[cls].items():
            plines.append(dict(cls=cls, disc=d, amt=(-v if cls in PL_EXPENSE else v), inc=v))
    def s_(classes):
        return sum(x['inc'] for x in plines if x['cls'] in classes)
    sub = dict(gross=s_(('매출액', '매출원가')), op=s_(('매출액', '매출원가', '판매비와관리비')),
               pbt=s_([c for c in pl if c != '법인세비용']), ni=s_(list(pl)))
    # ---------------- 기타포괄손익 (원천 기준: 지배 몫)
    oci_acc = [a for a in m.acc_order if m.acc[a]['type'] == '자본-OCI누계']
    oci_parent = {a: 0 for a in oci_acc}
    recycle = {a: 0 for a in oci_acc}
    for e in cur:
        if e['acct'] in oci_parent:
            if e.get('oci') == 'EQTX':
                continue          # 지분변동 OCI 재귀속은 자본변동표 지분변동 줄에서
            if e.get('oci') == 'STEP_TR':
                continue          # 단계취득 이전 보유지분 OCI 의 이익잉여금 대체는 자본변동표 대체 줄에서
            if e.get('oci') == 'RECYCLE':
                # 재분류조정도 지배 몫 기타포괄손익 변동이다 (총액 oci_parent 에 포함, recycle 은 그중 재분류분)
                recycle[e['acct']] += -e['amt']
                oci_parent[e['acct']] += -e['amt']
            elif e['sec'] == '처분':
                continue          # 비재분류 OCI 의 이익잉여금 대체는 자본변동표에서
            else:
                oci_parent[e['acct']] += -e['amt']
    for s in P.scope[1:]:
        T = P.tr[s]
        O = P.info[s]['open']
        acq_in = m.co[s]['acq'] >= P.F
        for a in oci_acc:
            if a == A['CTA'] and m.co[s]['foreign']:
                now, opn = T['cta'], (0 if acq_in else T['cta_open'])
            else:
                now = T['krw'].get(a, 0) if a in T['eq_hist'] else 0
                opn = 0 if acq_in else O['hist'].get(a, 0)
            oci_parent[a] += -(now - opn)
    parent_unknown = []
    parent_derived = []
    pb = m.bal[m.parent][P.k]
    if parent_open is None and opening_eq is not None:
        # 첫 기간(전기 이월 없음)이고 04 개시자본을 받은 경우: 지배기업 기초 OCI 누계(공시계정별)
        #   = 개시자본 연결 OCI 누계 - 종속기업 열 기초 OCI(취득 전 포함) - 개시분개 OCI(취득 전 제거, 비지배 몫 등)
        # 당기 취득 종속기업만 있으면 개시자본 OCI 누계가 곧 지배기업 기초 OCI 누계다
        by_d = {}
        for a in oci_acc:
            by_d.setdefault(m.acc[a]['disc'], []).append(a)
        for d, accts_d in by_d.items():
            grp = sum(e['amt'] for e in P.E if e['sec'] == '개시' and e['acct'] in accts_d)
            for s in P.scope[1:]:
                if m.co[s]['acq'] >= P.F:
                    continue
                for a in accts_d:
                    grp += P.tr[s]['cta_open'] if (a == A['CTA'] and m.co[s]['foreign']) else P.info[s]['open']['hist'].get(a, 0)
            p_open = -opening_eq.get(d, 0) - grp           # 부호 금액(대변 -)
            p_now = sum(pb.get(a, 0) for a in accts_d)
            if p_now or p_open:
                tgt = next((a for a in accts_d if a in pb), accts_d[0])
                oci_parent[tgt] += -(p_now - p_open)
                parent_derived.append(d)
    else:
        for a in oci_acc:
            now = pb.get(a, 0)
            if parent_open is not None:
                oci_parent[a] += -(now - parent_open.get(a, 0))
            elif now:
                parent_unknown.append(a)
    oci_by_disc = {}
    for a in oci_acc:
        d = m.acc[a]['disc']
        oci_by_disc.setdefault(d, dict(gen=0, recycle=0, reclass=m.disc_cls.get(d, {}).get('recycle', True)))
        oci_by_disc[d]['gen'] += oci_parent[a] - recycle[a]
        oci_by_disc[d]['recycle'] += recycle[a]
    # 종속기업 이익잉여금 직접 변동(consol_entries.nci_current, nci='TR'). 그 종속기업에 비재분류 OCI 계정이 있으면
    # 기타포괄손익누계의 이익잉여금 대체로 본다: OCI 발생액 = 순변동 + 대체액, 비지배 몫도 OCI 로 귀속(비지배지분 열 안 대체는 0).
    # 비재분류 OCI 계정이 없으면 그 밖의 자본변동
    tr_rows = []          # (지배 몫 대체액, 비지배 몫, 대상 OCI 공시계정 또는 None)
    for s in P.scope[1:]:
        dre = P.info[s].get('dre')
        if not dre:
            continue
        nci_tr = -sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'TR' and e['blk'] == s)
        own_tr = dre - nci_tr
        T = P.tr[s]
        cand = [a for a in T['eq_hist'] if m.acc[a]['type'] == '자본-OCI누계' and a != A['CTA']
                and m.disc_cls.get(m.acc[a]['disc'], {}).get('recycle_set') is False]
        tgt = None
        if cand:
            O = P.info[s]['open']
            a = max(cand, key=lambda x: T['eq_hist'][x] - O['hist'].get(x, 0))    # 감소(부호 +)가 가장 큰 계정
            tgt = m.acc[a]['disc']
            oci_by_disc.setdefault(tgt, dict(gen=0, recycle=0, reclass=False))
            oci_by_disc[tgt]['gen'] += own_tr
            nci_oci += nci_tr
        tr_rows.append((own_tr, nci_tr, tgt))
    peq_rows = _parent_equity(m, P, pb, parent_open, oci_by_disc)
    nci_other = sum(x[1] for x in tr_rows if x[2] is None)
    # 다단계: 종속기업 보유 지배기업 주식 처분 차액의 비지배 몫(consol_structure, nci='TS')은 그 밖의 자본변동
    nci_ts = -sum(e['amt'] for e in cur if e['acct'] == A['NCI'] and e.get('nci') == 'TS')
    if nci_ts:
        nci_other += nci_ts
    oci_own = sum(x['gen'] + x['recycle'] for x in oci_by_disc.values())
    ci = dict(ni=ni, oci=oci_by_disc, oci_own=oci_own, oci_nci=nci_oci, oci_total=oci_own + nci_oci,
              tci=ni + oci_own + nci_oci, own_ni=own_ni, nci_ni=nci_ni, own_tci=own_ni + oci_own, nci_tci=nci_ni + nci_oci,
              parent_unknown=parent_unknown)
    if any(not x['reclass'] for x in oci_by_disc.values()):
        # 비지배 몫 기타포괄손익을 재분류 구분별로 나눈다(공시 포괄손익계산서 그룹 배치). 재분류되지 않는 공시계정이 있을 때만 싣는다
        nr = sum(e['amt'] for e in cur if e['kind'] == '비지배지분' and e['acct'] in m.acc and e['acct'] != A['NCI']
                 and m.acc[e['acct']]['type'] == '자본-OCI누계' and not m.disc_cls.get(m.acc[e['acct']]['disc'], {}).get('recycle', True))
        nr += sum(x[1] for x in tr_rows if x[2] is not None)
        ci['oci_nci_grp'] = dict(reclass=nci_oci - nr, noreclass=nr)
    if parent_derived:
        ci['parent_derived'] = parent_derived       # 첫 기간 지배기업 기초 OCI 를 개시자본에서 얻은 공시계정(있을 때만 싣는다: 기준선 해시 유지)
    # ---------------- 자본변동표
    eq_discs = [x['disc'] for x in bs if x['sec'] == '자본' and not x.get('nci')]
    close = {x['disc']: x['amt'] for x in bs if x['sec'] == '자본' and not x.get('nci')}
    close_nci = nci_bal
    re_d = m.acc[A['RE']]['disc']
    rows_mv = ('ni', 'oci', 'div_own', 'div_nci', 'acq', 'disp', 'transfer', 'other')
    if has_eqtx:
        rows_mv = rows_mv[:6] + ('eqtx',) + rows_mv[6:]
    mv = {r: {d: 0 for d in eq_discs + ['NCI']} for r in rows_mv}
    if has_eqtx:
        for e in cur:
            if e['kind'] != '지분변동':
                continue
            if e.get('oci') == 'EQTX' or e.get('eqtx') == 'CAP':
                d = m.acc[e['acct']]['disc']
                if d in mv['eqtx']:
                    mv['eqtx'][d] += -e['amt']
        mv['eqtx']['NCI'] += nci_eqtx
    mv['ni'][re_d] += own_ni
    mv['ni']['NCI'] += nci_ni
    for d, x in oci_by_disc.items():
        if d in mv['oci']:
            mv['oci'][d] += x['gen'] + x['recycle']
    mv['oci']['NCI'] += nci_oci
    if consol_structure.active(m):
        # 다단계: 지배기업 배당 중 연결실체(자기주식 보유 종속기업) 수취분은 연결 배당이 아님
        mv['div_own'][re_d] -= consol_structure.div_total(m, P.k, m.parent) - sum(x[2] for x in getattr(P, 'div_pairs', []) if x[0] == m.parent)
    else:
        mv['div_own'][re_d] -= sum(r['total'] for r in m.div[P.k] if r['payer'] == m.parent)
    mv['div_nci']['NCI'] -= nci_div
    # 불균등배당 부의 이전(consol_entries.dividends, eqtx='DIV'): 지배기업 소유주 자본 계정, 배당 줄에 함께 표시
    for e in cur:
        if e['kind'] == '배당' and e.get('eqtx') == 'DIV':
            d = m.acc[e['acct']]['disc']
            if d in mv['div_nci']:
                mv['div_nci'][d] += -e['amt']
    mv['acq']['NCI'] += nci_acq
    mv['disp']['NCI'] -= nci_disp
    for e in cur:
        if e['sec'] == '처분' and e['acct'] in oci_parent and e.get('oci') != 'RECYCLE':
            d = m.acc[e['acct']]['disc']
            mv['transfer'][d] += -e['amt']
            mv['transfer'][re_d] += e['amt']
    for e in cur:
        if e.get('oci') == 'STEP_TR' and e['acct'] in oci_parent and m.acc[e['acct']]['disc'] in mv['transfer']:
            d = m.acc[e['acct']]['disc']
            mv['transfer'][d] += -e['amt']
            mv['transfer'][re_d] += e['amt']
    for own_tr, nci_tr, tgt in tr_rows:
        if tgt is not None and tgt in mv['transfer']:
            mv['transfer'][tgt] -= own_tr     # 발생액은 위 oci_by_disc(OCI 줄)에 들어 있다
            mv['transfer'][re_d] += own_tr
        else:
            mv['other'][re_d] += own_tr
            mv['other']['NCI'] += nci_tr
    for amt, tgt in peq_rows:
        if tgt is not None and tgt in mv['transfer']:
            mv['transfer'][tgt] -= amt
            mv['transfer'][re_d] += amt
        else:
            mv['other'][re_d] += amt
    if nci_ts:
        mv['other']['NCI'] += nci_ts
    # 이익잉여금에 직접 넣은 당기 수기조정(자본 항목 간 대체, 전기오류 등)은 그 밖의 자본변동
    re_accts = [a for a in m.acc_order if m.acc[a]['disc'] == re_d and m.acc[a]['type'] in EQUITY]
    mv['other'][re_d] += -sum(e['amt'] for e in cur if e['kind'] == '수기조정' and e['acct'] in re_accts)
    open_src = '이월' if opening_eq is not None else '역산'
    if opening_eq is None:
        opening_eq = {}
        for d in eq_discs:
            opening_eq[d] = close.get(d, 0) - sum(mv[r][d] for r in mv)
        opening_eq['비지배지분'] = close_nci - sum(mv[r]['NCI'] for r in mv)
    rst = [e for e in P.E if e['kind'] == consol_acq.KIND_MP and e['sec'] == '개시']
    if rst and open_src == '이월':
        # 측정기간 조정(U15): 전기 이월 잠정 금액을 확정 금액으로 소급 재작성한 기초(K-IFRS 제1103호 문단 49)
        opening_eq = dict(opening_eq)
        for e in rst:
            a = e['acct']
            if a == A['NCI']:
                opening_eq['비지배지분'] = opening_eq.get('비지배지분', 0) - e['amt']
            elif m.acc[a]['type'] in EQUITY:
                opening_eq[m.acc[a]['disc']] = opening_eq.get(m.acc[a]['disc'], 0) - e['amt']
        P.checks.append(('자본변동표 기초: 전기 이월 잠정 금액을 측정기간 조정 확정 금액으로 소급 재작성한 금액', -sum(e['amt'] for e in rst if e['acct'] == A['NCI']),
                         'INFO'))
    capital_discs = [d for d in eq_discs if d != re_d and d not in oci_by_disc]
    # 자본 구성(자본금·자본잉여금 등) 변동: 기초를 전기 이월로 받고 지배기업 기초 자본도 알면 원천별로 직접 계산한다
    #   지배기업 열 변동 + 종속회사 열 변동(기초 이월 또는 취득일 0 대비) + 당기 조정분개(개시 제외)
    # 개시분개가 전기말 구성을 그대로 이월했으면 기초 + 변동 = 기말 이 성립한다 (V12). 그 밖은 종전처럼 잔차로 채운다
    cap_checked = []
    if open_src == '이월' and parent_open is not None:
        for d in capital_discs:
            accts_d = [a for a in m.acc_order if m.acc[a]['disc'] == d and m.acc[a]['type'] in EQUITY and a != A['NCI']]
            x = sum(pb.get(a, 0) - parent_open.get(a, 0) for a in accts_d)
            for s in P.scope[1:]:
                acq_in = m.co[s]['acq'] >= P.F
                O = P.info[s]['open']
                x += sum(P.tr[s]['krw'].get(a, 0) - (0 if acq_in else O['hist'].get(a, 0)) for a in accts_d)
            x += sum(e['amt'] for e in cur if e['acct'] in accts_d)
            mv['other'][d] = -x - sum(mv[r][d] for r in mv if r != 'other')
            cap_checked.append(d)
    for d in capital_discs:
        if d not in cap_checked:
            mv['other'][d] = close.get(d, 0) - opening_eq.get(d, 0) - sum(mv[r][d] for r in mv if r != 'other')
    ce = dict(discs=eq_discs, open={d: opening_eq.get(d, 0) for d in eq_discs}, open_nci=opening_eq.get('비지배지분', 0), mv=mv,
              close=close, close_nci=close_nci, src=open_src, capital_discs=capital_discs, capital_checked=cap_checked)
    ce['diff'] = {d: ce['open'][d] + sum(mv[r][d] for r in mv) - close.get(d, 0) for d in eq_discs}
    ce['diff']['NCI'] = ce['open_nci'] + sum(mv[r]['NCI'] for r in mv) - close_nci
    return dict(bs=bs, bs_tot=tot, pl=plines, pl_sub=sub, ni=ni, nci_ni=nci_ni, own_ni=own_ni, ci=ci, ce=ce,
                nci=dict(open=sum(e['amt'] for e in P.E if e['acct'] == A['NCI'] and e['sec'] == '개시') * -1,
                         acq=nci_acq, ni=nci_ni, oci=nci_oci, div=-nci_div, disp=-nci_disp, close=nci_bal)
                | ({'other': nci_other} if nci_other else {}) | ({'eqtx': nci_eqtx} if nci_eqtx else {}))


def _parent_equity(m, P, pb, parent_open, oci_by_disc):
    """지배기업 자체 자본 항목 사이 대체(준비금 전입, 이익소각, 기타포괄손익의 이익잉여금 대체). 반환 [(이익잉여금 증가액, 상대 OCI 공시계정 또는 None)].

    지배기업자본변동 시트 행이 있으면 그 행대로, 없으면 전기말 지배기업 자본(이월)과 견준 이익잉여금 직접 변동이 자본-기타 변동과 상쇄되거나
    비재분류 기타포괄손익 계정 변동이 있을 때만 대체로 본다. 설명되지 않는 변동은 자본변동표 차이로 남긴다(V12)."""
    acc, RE = m.acc, m.A['RE']
    re_a = [a for a in pb if acc[a]['type'] == '자본-이익잉여금']
    re_a += [a for a in (parent_open or {}) if a in acc and acc[a]['type'] == '자본-이익잉여금' and a not in re_a]
    direct = None
    if parent_open is not None:
        dv = consol_structure.div_total(m, P.k, m.parent) if consol_structure.active(m) else sum(r['total'] for r in m.div[P.k] if r['payer'] == m.parent)
        direct = -sum(pb.get(a, 0) - parent_open.get(a, 0) for a in re_a) + dv
        # 지분법 장부의 지분법이익잉여금변동은 지분법환원 분개가 되돌린다(연결 변동 아님)
        direct -= sum(q['req'] - q['req_open'] for s in P.scope[1:] for q in [P.info[s].get('eqm')] if q)
    out = []
    rows = (getattr(m, 'peq', None) or [[] for _ in range(m.K)])[P.k]

    def oci(a, amt):
        d = acc[a]['disc']
        oci_by_disc.setdefault(d, dict(gen=0, recycle=0, reclass=m.disc_cls.get(d, {}).get('recycle', True)))
        oci_by_disc[d]['gen'] += amt
        return d
    for r in rows:
        v = r0(r['amt'])
        td, ti = acc[r['dec']]['type'], acc[r['inc']]['type']
        if td == ti == '자본-이익잉여금':
            continue
        if ti == '자본-이익잉여금':
            out.append((v, oci(r['dec'], v) if td == '자본-OCI누계' else None))
        elif td == '자본-이익잉여금':
            out.append((-v, oci(r['inc'], -v) if ti == '자본-OCI누계' else None))
        elif '자본-OCI누계' in (td, ti):
            P.checks.append((f'지배기업자본변동: {r["dec"]}에서 {r["inc"]}로 대체한 {v:,.0f} 은 이익잉여금을 거치지 않아 자본변동표에 자동 반영하지 않음', v, 'REVIEW'))
    tol = max(m.tol, 1)
    if direct is None:
        return out
    rest = direct - sum(x for x, _ in out)
    if abs(rest) <= tol:
        return out              # 끝전은 자본변동표 차이(V12)로 판정
    if not rows:
        cap = -sum(pb.get(a, 0) - parent_open.get(a, 0) for a in dict.fromkeys(list(pb) + list(parent_open))
                   if a in acc and acc[a]['type'] == '자본-기타' and a != m.A['NCI'])
        chg = {a: pb.get(a, 0) - parent_open.get(a, 0) for a in dict.fromkeys(list(pb) + list(parent_open)) if a in acc and acc[a]['type'] == '자본-OCI누계'
               and m.disc_cls.get(acc[a]['disc'], {}).get('recycle_set') is False}
        chg = {a: v for a, v in chg.items() if abs(v) >= 0.5}
        if abs(rest + cap) <= tol:
            P.checks.append((f'지배기업 이익잉여금 직접 변동 {rest:,.0f} 이 자본금·자본잉여금 등 변동과 반대로 같은 금액: 자본 항목 사이 대체(준비금 전입, 이익소각 등)로 '
                             '자본변동표에 표시', rest, 'INFO'))
            return out + [(rest, None)]
        if chg:
            a = max(chg, key=lambda x: chg[x] if rest > 0 else -chg[x])
            P.checks.append((f'지배기업 이익잉여금 직접 변동 {rest:,.0f} 을 {a} 의 이익잉여금 대체로 봄. 이익소각 등 다른 거래가 섞였으면 지배기업자본변동 시트에 '
                             '거래별로 넣어 주십시오', rest, 'REVIEW'))
            return out + [(rest, oci(a, rest))]
    P.checks.append((f'지배기업 이익잉여금 직접 변동 중 {rest:,.0f}(증가 +)의 원인을 알 수 없습니다. 준비금 전입, 이익소각, 기타포괄손익 대체 등이면 '
                     '지배기업자본변동 시트에 넣어 주십시오', rest, 'REVIEW'))
    return out


def nci_expected(m, P):
    """비지배지분 독립 재계산. 종속기업이 보유한 관계기업 지분법 조정의 비지배 몫(1 - 유효지분율)을 보유 종속기업에 더한다(U20)."""
    out = _nci_expected(m, P)
    for h, v in (getattr(P, 'asc_nci', None) or {}).items():
        out[h] = out.get(h, 0) + v
    return out


def _nci_expected(m, P):
    """비지배지분 독립 재계산 (비례지분 측정): 비지배지분율 x (종속기업 순자산 + FV차액 순액 - 상향 미실현 순액) + 비지배 영업권."""
    if consol_structure.active(m):
        return consol_structure.nci_expected(m, P)       # 다단계: 직접 비지배율 x 연립방정식 Y
    out = {}
    for s in P.scope[1:]:
        if 'disp' in P.info[s]:
            out[s] = 0
            continue
        c = m.co[s]
        T = P.tr[s]
        L = P.led[s]
        na = sum(v for a, v in T['krw'].items() if (m.acc[a]['type'] if a in m.acc else '자산') in ('자산', '부채'))
        fvd = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
        # 비지배 영업권(일부처분 nci_transfer): 영업권 장부금액 x 비지배 영업권 비율
        # man_nci: 수기조정 비지배 배분 Y 손익 누계(consol_entries._manual_nci, 종속기업 장부 조정)
        out[s] = r0(c['nci'] * (na + fvd - P.up_bal.get(s, 0) + L.get('man_nci', 0))) + r0(L.get('gw_nci', 0.0) * L['gw_book'])
        if 'pref' in L:
            # 우선주·기타 자본요소(U19): 보통주 몫 n_c x (조정 순자산 - 우선주 몫) + 우선주 몫 x n_p + 취득일 측정 차이
            out[s] = consol_pref.expected(m, P, s, na + fvd - P.up_bal.get(s, 0))
        if L.get('d0'):
            # 취득 전 결의 배당 미지급분(U15, KC-NCI-008): (1 - n) x D0
            out[s] += r0((1 - c['nci']) * L['d0'])
    return out


def cta_expected(m, P):
    """지배기업 몫 해외사업환산차이 누계 독립 재계산."""
    out = {}
    for s in P.scope[1:]:
        c = m.co[s]
        keep = ((P.info[s].get('disp') or {}).get('loc') or {}).get('cta_keep')
        if keep:
            # 일반기업회계기준 지배력 상실(처분비율 실현): 잔여 몫 환산차이는 연결 기타포괄손익누계에 남는다
            out[s] = dict(sub=-keep, gw=0, fvd=0)
            continue
        if not c['foreign'] or 'disp' in P.info[s]:
            continue
        T = P.tr[s]
        L = P.led[s]
        sub_cta = T['cta'] - r0(c['nci'] * T['cta'])
        gw = L['gw_book'] - r0(L['gw_fc'] * c['acq_rate']) - L.get('gw_hist_adj', 0) if L['gw_book'] else 0
        if 'gw' in P.info[s] and L['gw_book']:
            # 상각 영업권: 역사적 원화 금액 = 취득일 환율 금액 - 상각(평균환율) - 손상
            gw_hist = r0(L['gw_fc'] * c['acq_rate']) + sum(e['amt'] for e in P.E if e['blk'] == s and e['acct'] == m.A['GW']
                                                           and e['kind'] in ('영업권상각', '수기조정', '영업권손상')) + L.get('gw_hist_adj', 0)
            gw = L['gw_book'] - gw_hist
        fvd_now = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
        fvd_hist = sum(r0(it['fvd'] * c['acq_rate']) for it in m.ppa[s])
        fvd_hist -= r0(sum(it['fvd'] * it['tax'] for it in m.ppa[s]) * c['acq_rate'])
        amort_hist = sum(-e['amt'] for e in P.E if e['blk'] == s and e['kind'] == 'PPA상각' and e['acct'] in [it['accum'] for it in m.ppa[s]])
        if 'rl' in L:
            # 비상각 항목 실현(U10): 자산 계정 대변 줄(평균환율 역사적 금액)
            ra_acc = [it['acct'] for it in m.ppa[s] if it.get('real') and it['acct'] not in [x['accum'] for x in m.ppa[s]]]
            amort_hist += sum(-e['amt'] for e in P.E if e['blk'] == s and e['kind'] == 'PPA상각' and e['acct'] in ra_acc)
        tax_hist = sum(e['amt'] for e in P.E if e['blk'] == s and e['kind'] == 'PPA상각' and e['acct'] == m.A['DTL'])
        fvd_cta = fvd_now - (fvd_hist - amort_hist + tax_hist)
        if L.get('gw_mt') and L.get('gw_nci') and gw:
            gw = gw - r0(L['gw_nci'] * gw)       # 다단계: 영업권 환산차이 중 보유회사 비지배 간접 몫 제외
        out[s] = dict(sub=-sub_cta, gw=gw, fvd=r0(c['share'] * fvd_cta))
    for s, h, v in consol_structure.holder_fx_expected(m, P):
        out.setdefault(s, dict(sub=0, gw=0, fvd=0))['hold'] = v
    for s, x in ((P.st or {}).get('subs') or {}).items():
        keep = (x.get('retained') or {}).get('cta_keep')
        if s not in P.scope and keep:
            out[s] = dict(sub=-keep, gw=0, fvd=0)
    # 기능통화가 표시통화와 같은 회사가 자기 장부에 해외사업환산손익 역할 계정 잔액을 둔 경우(예: 자체 해외지점 환산차이)는
    # 연결 환산차이가 아니라 그 회사의 일반 기타포괄손익이다: 지배기업은 잔액 전액, 국내 종속기업은 취득 후 변동의 지배 몫
    cta = m.A['CTA']
    for s in P.scope:
        c = m.co[s]
        if c['foreign'] or cta not in m.bal_rows.get(s, ()) or (s != m.parent and 'disp' in P.info[s]):
            continue
        now = P.tr[s]['krw'].get(cta, 0)
        if s == m.parent:
            own = now
        else:
            base = now - r0(m.acq_eq[s].get(cta, 0))
            own = base - r0(c['nci'] * base)
        out[s] = dict(sub=-own, gw=0, fvd=0, own_book=True)
    return out


# ------------------------------------------------------------------ 고정 줄 양식(정책의 양식 값이 layout fixed 일 때)
def _node_vals(nodes, leaves, src):
    """양식 노드 값: leaves 합, sum(of), calc/check(부호 항), value(원천)."""
    vals = {}
    for n in nodes:
        t = n['type']
        if t == 'leaves':
            vals[n['key']] = sum(a for _, a in leaves.get(n['key'], []))
        elif t == 'value':
            vals[n['key']] = src[n['src']]
    for _ in range(3):      # sum/calc 는 뒤 노드를 참조할 수 있어 몇 번 돈다
        for n in nodes:
            t = n['type']
            if t == 'sum' and all(k in vals for k in n['of']):
                vals[n['key']] = sum(vals[k] for k in n['of'])
            elif t in ('calc', 'check') and all(k in vals for k, _ in n['terms']):
                vals[n['key']] = sum(s * vals[k] for k, s in n['terms'])
    return vals


def present(m, fs):
    """정책이 고른 공시 양식이 고정 줄 양식이면 그 양식의 줄 값(공시계정 분류, 그룹 합계, 자본변동표 5구분)을 만든다.
    동적 양식(K-IFRS 기본)이면 None: 결과 JSON 에 아무것도 더하지 않는다."""
    import consol_policy
    pol = getattr(m, 'policy', None)
    if pol is None or not pol.explicit:
        return None
    form = consol_policy.load_form(pol.form_id('bs_template'))
    if form.get('layout') != 'fixed':
        return None
    A = m.A
    types_of = {}
    roles = getattr(m, 'acc_role', {}) or {}
    for a in m.acc_order:
        if a not in roles:
            types_of.setdefault(m.acc[a]['disc'], set()).add(m.acc[a]['type'])
    for a in m.acc_order:
        # 엔진 역할 계정(종속기업처분손익 등)의 계정유형은 명목값이다. 회사 계정이 있는 공시계정이면 그 유형으로 분류한다
        if a in roles and m.acc[a]['disc'] not in types_of:
            types_of[m.acc[a]['disc']] = {m.acc[a]['type']}
    cls_map, guess = {}, []
    keys_bs = {n['key'] for n in form['bs'] if n['type'] == 'leaves'}
    keys_pl = {n['key'] for n in form['pl'] if n['type'] == 'leaves'}

    def put(sec, disc, cls, valid):
        alt = pol.disc_alt.get(disc)
        if alt and alt not in valid:
            alt = None          # 잘못된 값은 consol_policy.build 가 V01 로 막는다
        g, gs = consol_policy.classify_disc(form, disc, sec, cls, types_of.get(disc, set()), alt)
        cls_map[disc] = g
        if gs:
            guess.append(f'{disc} 분류 {g}')
        return g
    bl = {}
    for x in fs['bs']:
        if x.get('nci'):
            continue
        g = put(x['sec'], x['disc'], x['cls'], keys_bs)
        bl.setdefault(g, []).append([x['disc'], x['amt']])
    pl = {}
    exp = set(form['pl_expense_groups'])
    for x in fs['pl']:
        g = put('손익', x['disc'], x['cls'], keys_pl)
        pl.setdefault(g, []).append([x['disc'], -x['inc'] if g in exp else x['inc']])
    src = dict(own_ni=fs['own_ni'], nci_ni=fs['nci_ni'], ni=fs['ni'])
    src['nci.close'] = fs['nci']['close']
    bv = _node_vals(form['bs'], bl, src)
    pv = _node_vals(form['pl'], pl, src)
    # 자본변동표: 공시계정 열을 5구분으로 합친다
    ce = fs['ce']
    cols = [k for k, _ in form['ce_cols']]
    agg = lambda dct: {c: sum(v for d, v in dct.items() if cls_map.get(d) == c) for c in cols}
    cev = dict(cols=cols, open=agg(ce['open']), close=agg(ce['close']),
               mv={r: agg({d: v for d, v in x.items() if d != 'NCI'}) for r, x in ce['mv'].items()})
    for gs in guess:
        msg = ('INFO', 'bs_template', f'공시 분류 추정(공시계정 시트 표시구분(일반기업회계기준) 공란): {gs}')
        if msg not in pol.review:
            pol.review.append(msg)
    return dict(id=form['id'], bs=dict(leaves=bl, vals=bv), pl=dict(leaves=pl, vals=pv), ce=cev, cls=cls_map)
