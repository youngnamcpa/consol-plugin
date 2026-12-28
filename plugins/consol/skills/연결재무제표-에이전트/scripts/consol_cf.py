# -*- coding: utf-8 -*-
"""연결현금흐름표 (합산법, 간접법).

  1. 회사별 CF(기능통화)를 환산: 활동 항목은 평균환율, 기초현금은 개시환율(당기 취득은 취득일 환율), 기말현금은 마감환율
     회사별 환율변동효과 = 기말 - 기초 - 활동 합계 (제1007호 문단 28 의 별도 표시 항목)
  2. 내부거래 현금흐름 제거: CF내부거래 시트 + 종속기업 배당(지배기업 수취분) 자동
  3. 손익 조정의 비현금 상쇄: 당기순이익 줄에 연결조정 손익을 더하고, 같은 금액을 조정 항목에서 되돌린다
  4. 연결범위 변동: 종속기업 취득·처분 대가를 순현금흐름(대가 - 취득·처분 현금)으로 바꾸고 투자활동에 표시 (제1007호 문단 39)
  5. 지배력 유지 지분거래 현금: 재무활동(제1007호 문단 42A), 종속기업 증자 중 지배기업 납입분은 내부 현금흐름으로 제거(consol_events.cf_adjust)
  6. 기말현금 = 연결 재무상태표 현금및현금성자산 대사
"""
import consol_events
import consol_policy
import consol_structure
from consol_common import r0, PL

ACTS = ('영업', '투자', '재무')
FX_ACT = '환율변동효과'
ACQ_UNPAID = '취득관련원가 미지급분'


def _prior_cash(m, P, code):
    """CF 미제출 회사의 기초현금(기능통화)과 근거. 당기 취득 종속기업은 취득일 현금을 알 수 없어 0(취득 순현금도 대가만).
    직전 회계연도말 기준일이 같은 실행에 있으면 그 재무상태표 현금, 없으면 0."""
    c = m.co[code]
    if code != m.parent and c.get('acq') and c['acq'] >= P.F:
        return 0, '당기 취득, 취득일 현금 미상이라 0'
    prev = P.F - consol_events.ONE
    for kk, d in enumerate(m.dates):
        if d == prev:
            return sum(v for a, v in m.bal[code][kk].items() if m.acc[a]['disc'] == m.cash_disc), f'전기말 {d.isoformat()} 재무상태표 현금'
    return 0, '전기말 재무상태표가 이번 입력에 없어 0'


def build_cf(m, P, cons):
    k = P.k
    if not any(m.cf[code][k] for code in P.scope):
        # CF 입력 없음: 연결 현금흐름표를 만들지 않는다(V11·V14 현금은 INFO, 공시CF 는 미작성 표시)
        bs_cash = sum(v for a, v in cons.items() if m.acc[a]['disc'] == m.cash_disc)
        return dict(omitted=True, lines=[], cos={}, opening=None, open_adj=0, fx=None, flows=None, closing=None, bs_cash=bs_cash,
                    acts={}, ni_line=None, notes=[], fx_cos={}, open_cos={}, close_cos={})
    col = {}        # key: {회사: 금액}
    order = []
    grp_of = {}
    co_rows = {}    # 회사별 대사

    def key_of(act, grp, item):
        key = (act, grp, item)
        if key not in col:
            col[key] = {}
            order.append(key)
        return key

    def find(act, item, code=None):
        for key in order:
            if key[2] == item and (act is None or key[0] == act):
                if code is None or code in col[key]:
                    return key
        return None
    ni_key = None
    # 이자·배당 분류 정책(U05): company_input 이 아니면 이자·배당 줄을 정책 활동으로 재분류한 뒤 합산(K-IFRS 제1007호 문단 31, 33, 34,
    # 일반기업회계기준 제2장 문단 2.61, 2.62, 2.71)
    pol = getattr(m, 'policy', None)
    idt = consol_policy.cf_id_targets(pol.values if pol is not None else None)
    moved = []

    def act_of(act, item, tag='', code=''):
        if not idt or act not in ACTS:
            return act
        lb = consol_policy.cf_id_label(item, tag)
        if lb is None or idt[lb] == act:
            return act
        moved.append((code, item, act, idt[lb]))
        return idt[lb]
    openings, fxs, closes = {}, {}, {}
    missing = []    # CF 미제출 회사 (회사, 기초현금, 기말현금, 기초 근거)
    tag_rows = []   # (회사, 태그, 대상회사, 줄 키, 표시통화 금액): 연결태그 종속취득대가·종속처분대가 행(대상회사별 분리용)
    for code in P.scope:
        c = m.co[code]
        T = P.tr[code]
        items = m.cf[code][k]
        disposed = m.disposed_at.get((code, k), False)
        if disposed:
            close_fc = c['disp_cash']
        else:
            close_fc = sum(v for a, v in m.bal[code][k].items() if m.acc[a]['disc'] == m.cash_disc)
        open_fc = sum(i['amt'] for i in items if i['act'] == '기초현금')
        flows = [i for i in items if i['act'] in ACTS]
        fx_in = [i['amt'] for i in items if i['act'] == FX_ACT]      # 회사 현금흐름표의 환율변동효과(외화 현금 보유분, 기능통화)
        if not items:
            # CF 미제출 회사: 기초현금 = 전기말 재무상태표 현금(같은 실행의 직전 회계연도말 기준일), 현금 증감 전액을 기타 영업활동으로 가정
            # 당기순이익은 당기순이익 줄에 두어(V11 CF 당기순이익 = 연결 당기순이익) 나머지 증감만 기타 줄에 둔다
            open_fc, src = _prior_cash(m, P, code)
            ni_fc = T['ni_fc']
            g, it = (ni_key[1], ni_key[2]) if ni_key else ('', '당기순이익')
            flows = [dict(act='영업', grp=g, item=it, amt=ni_fc, tag='당기순이익', target=''),
                     dict(act='영업', grp='기타', item='기타(자료 미제출)', amt=close_fc - open_fc - ni_fc, tag='', target='')]
            missing.append((code, open_fc, close_fc, src))
        ra = T['ra']
        if code == m.parent or not c['foreign']:
            r_open = 1.0
        elif c['acq'] >= P.F:
            r_open = c['acq_rate']
        else:
            r_open = P.info[code]['open']['rate']
        rc = T['rc']
        tot_fc = 0
        tot = 0
        # 해외 종속기업 당기순이익 줄: 손익계산서는 줄마다 환산하므로 한 금액으로 환산한 순이익과 끝전이 다르다.
        # 회사 현금흐름표 당기순이익 줄이 하나이고 기능통화 순이익과 같으면 환산 순이익(T ni)을 쓰고 끝전은 그 회사 환율변동효과로 간다
        ni_rows = [i for i in flows if i['tag'] == '당기순이익' or i['item'] == '당기순이익']
        ni_tr = None
        if (code != m.parent and c['foreign'] and len(ni_rows) == 1 and abs(ni_rows[0]['amt'] - T['ni_fc']) < 0.5
                and T['ni'] != r0(ni_rows[0]['amt'] * ra)):
            ni_tr = ni_rows[0]
        for i in flows:
            x = T['ni'] if i is ni_tr else r0(i['amt'] * ra)
            kk = key_of(act_of(i['act'], i['item'], i['tag'], code), i['grp'], i['item'])
            col[kk][code] = col[kk].get(code, 0) + x
            if i['tag'] in ('종속취득대가', '종속처분대가'):
                tag_rows.append((code, i['tag'], i['target'], kk, x))
            tot_fc += i['amt']
            tot += x
            if (i['tag'] == '당기순이익' or i['item'] == '당기순이익') and ni_key is None:
                ni_key = kk
        o = r0(open_fc * r_open)
        cl = r0(close_fc * rc)
        openings[code], closes[code] = o, cl
        fxs[code] = cl - o - tot
        co_rows[code] = dict(open_fc=open_fc, flows_fc=tot_fc, close_fc=close_fc, diff_fc=open_fc + tot_fc + sum(fx_in) - close_fc,
                             open=o, flows=tot, fx=fxs[code], close=cl,
                             ni_item=sum((T['ni'] if i is ni_tr else r0(i['amt'] * ra)) for i in ni_rows),
                             ni=T['ni'], r_open=r_open, ra=ra, rc=rc) | ({'fx_fc': sum(fx_in)} if fx_in else {})
        if ni_tr is not None:
            co_rows[code]['ni_tr'] = T['ni'] - r0(ni_tr['amt'] * ra)     # 환산 순이익 - 한 금액 환산(끝전, 환율변동효과에 반영)
    if ni_key is None:
        ni_key = key_of('영업', '당기순이익', '당기순이익')
    elim = {}       # key: 금액 (내부거래 제거)
    plx = {}        # key: 금액 (손익조정 상쇄)
    scope = {}      # key: 금액 (연결범위 변동)
    notes = []
    for code, o_fc, c_fc, src in missing:
        notes.append(('REVIEW', f'CF: {code} 현금흐름표 미제출. 기초현금 {o_fc:,.0f}({src}), 현금 증감 {c_fc - o_fc:,.0f} 전액을 영업활동 '
                      '당기순이익 줄과 "기타(자료 미제출)" 로 가정했습니다. 그 회사 현금흐름표를 받으면 다시 계산합니다(재요청 목록)'))

    def put(d, key, v):
        d[key] = d.get(key, 0) + v
    # 2) 내부거래
    fx_elim = 0     # CF내부거래 활동 '환율변동효과' 행: 내부 현금 이동을 양쪽 다른 환율로 환산한 차이를 환율변동효과에서 제거(M20)
    for r in m.cfint[k]:
        if r['act'] == FX_ACT:
            fx_elim -= r0(r['amt'])
            notes.append(('REVIEW', f'CF내부거래: {r["co"]} 환율변동효과 {-r0(r["amt"]):,.0f} 조정({r["memo"]}). 내부 현금 이동 양쪽 환산 차이인지 검토 부탁드립니다'))
            continue
        kk = find((act_of(r['act'], r['item']) if r['act'] else None), r['item'], r['co'])
        if kk is None:
            kk = key_of(r['act'] or '영업', '내부거래', r['item'])
            notes.append(('REVIEW', f'CF내부거래: {r["co"]} 의 CF 항목 "{r["item"]}" 없음, 새 줄 생성'))
        put(elim, kk, -r0(r['amt']))
    if consol_structure.active(m):
        # 다단계: 연결실체 내 배당 쌍(지급회사, 수취회사) 전부(지배기업이 자기주식 보유 종속기업에 지급한 배당 포함)
        pairs = [(payer, recv, amt) for payer, recv, amt, _ in getattr(P, 'div_pairs', []) if amt]
    else:
        pairs = [(s, m.parent, P.info[s].get('div_parent', 0)) for s in P.scope[1:] if P.info[s].get('div_parent', 0)]
    for s, recv, Dp in pairs:
        for code, name, v in ((recv, m.cfname['배당금수취'], -r0(Dp)), (s, m.cfname['배당금지급'], r0(Dp))):
            kk = find(None, name, code)
            if kk is None:
                kk = key_of(act_of('영업' if code == recv else '재무', name), '내부거래', name)
                notes.append(('REVIEW', f'CF: {code} 의 "{name}" 항목 없음, 배당 내부거래 제거를 새 줄로 처리'))
            put(elim, kk, v)
    # 3) 손익 조정 상쇄
    pl_total = 0
    for e in P.E:
        if e['acct'] in m.acc and m.acc[e['acct']]['type'] in PL:
            pl_total += e['amt']
            if e.get('cf'):
                kk = find('영업', e['cf'])
                if kk is None:
                    kk = key_of('영업', '연결조정', e['cf'])
                put(plx, kk, e['amt'])
    put(plx, ni_key, -pl_total)
    # 4) 연결범위 변동
    open_adj = 0
    # 연결태그 행을 대상회사별로 나눈다. 대상회사 칸이 공란인 행은 그 기간 같은 지급회사의 대상회사 지정 행이 없는 첫 종속기업에 배정한다
    # (같은 항목명 줄에 여러 종속기업 대가가 있어도 줄 전체가 아니라 그 종속기업 몫만 되돌린다)
    events = {'종속취득대가': [s for s in P.scope[1:] if m.co[s]['acq'] >= P.F],
              '종속처분대가': [s for s in P.scope[1:] if m.disposed_at.get((s, k))]}

    def payers_of(tag, s):
        if tag == '종속처분대가':
            return {m.parent}
        c = m.co[s]
        return {h['h'] for h in c['holders'] if h['kind'] in ('acq', 'pre')} if consol_structure.active(m) else {m.parent}
    alloc = {}      # (태그, 종속기업): [(줄 키, 금액)] 줄 키 순서 유지
    for tag, subs in events.items():
        named = {(code, tg) for code, t, tg, _, _ in tag_rows if t == tag and tg}
        for code, t, tg, kk, x in tag_rows:
            if t != tag:
                continue
            if tg:
                s_ = tg if tg in subs and code in payers_of(tag, tg) else None
            else:
                cand = [s for s in subs if code in payers_of(tag, s) and (code, s) not in named]
                s_ = cand[0] if cand else None
                if len(cand) > 1:
                    notes.append(('REVIEW', f'CF: {code} 연결태그 {tag} 행 "{kk[2]}" 대상회사 공란, 같은 기간 대상 후보 {", ".join(cand)} 중 {s_} 에 배정'
                                  '(대상회사 칸 입력)'))
            if s_ is None:
                continue
            lst = alloc.setdefault((tag, s_), [])
            for j, (kj, vj) in enumerate(lst):
                if kj == kk:
                    lst[j] = (kj, vj + x)
                    break
            else:
                lst.append((kk, x))
    for s in P.scope[1:]:
        c = m.co[s]
        if c['acq'] >= P.F:
            # 다단계: 취득대가를 지급한 보유회사(중간지배기업 포함) CF 에서 찾는다
            tagged = alloc.get(('종속취득대가', s), [])
            acq_cash = openings.get(s, 0)
            open_adj -= acq_cash
            name = m.cfname['종속기업 취득']
            if tagged:
                for i_t, (kk0, v) in enumerate(tagged):
                    put(scope, kk0, -v)
                    put(scope, key_of('투자', kk0[1], name), v + (acq_cash if i_t == 0 else 0))
            else:
                put(scope, key_of('투자', '연결범위변동', name), acq_cash)
                notes.append(('REVIEW', f'CF: {s} 취득대가 지급 항목(연결태그 종속취득대가) 없음, 취득 현금만 표시'))
            # 단계취득: 취득 순현금은 이번 추가 대가 현금만(consol_events.step_cf_check)
            consol_events.step_cf_check(m, P, s, sum(v for _, v in tagged) if tagged else None, notes)
            ac = P.info[s].get('acq_cost', 0)
            if ac:
                # 자본화된 취득관련원가(U15): 연결 비용이므로 영업활동 유출. 지배기업 취득대가 줄(투자)에서 빼 당기순이익 줄에 남긴다
                paid = P.info[s].get('acq_cost_paid')
                if tagged and paid is not None:
                    # 현금 지급액만 투자에서 빼고, 미지급분은 당기순이익에 든 비용을 비현금 조정으로 되돌린다
                    put(scope, key_of('투자', tagged[0][0][1], name), paid)
                    if ac - paid:
                        put(plx, key_of('영업', '연결조정', ACQ_UNPAID), ac - paid)
                    notes.append(('INFO', f'CF: {s} 자본화 취득관련원가 {ac:,.0f} 중 지급액 {paid:,.0f} 을 투자활동 취득대가에서 영업활동으로 재분류, '
                                  f'미지급 {ac - paid:,.0f} 은 영업활동 비현금 조정. 다음 회계연도 지급분은 영업활동 현금흐름'))
                elif tagged:
                    put(scope, key_of('투자', tagged[0][0][1], name), ac)
                    parts = m.acqx[s]['parts']
                    cash = parts.get('현금', 0) if parts else c['cons']
                    imp = -sum(v for _, v in tagged) - cash
                    if abs(imp - ac) > max(m.tol, 1):
                        notes.append(('REVIEW', f'CF: {s} 취득관련원가 {ac:,.0f} 을 모두 지급한 것으로 보아 영업활동으로 옮겼습니다. 취득대가 현금 유출 '
                                      f'{-sum(v for _, v in tagged):,.0f} 에서 현금 이전대가 {cash:,.0f} 를 빼면 {imp:,.0f} 입니다. 미지급분이 있으면 취득대가 시트 '
                                      '현금 지급액 칸에 실제 지급액을 넣어 주십시오'))
                    notes.append(('INFO', f'CF: {s} 자본화 취득관련원가 {ac:,.0f} 을 투자활동 취득대가에서 영업활동(당기순이익)으로 재분류'))
                else:
                    put(plx, key_of('영업', '연결조정', m.acqx[s]['ac_acct']), ac)
                    notes.append(('REVIEW', f'CF: {s} 취득대가 지급 항목(종속취득대가 태그) 없음, 취득관련원가 {ac:,.0f} 을 비현금 조정으로 되돌림(영업활동 분류 확인)'))
        if m.disposed_at.get((s, k)):
            tagged = alloc.get(('종속처분대가', s), [])
            cash = closes.get(s, 0)
            name = m.cfname['종속기업 처분']
            if tagged:
                for i_t, (kk0, v) in enumerate(tagged):
                    put(scope, kk0, -v)
                    put(scope, key_of('투자', kk0[1], name), v - (cash if i_t == 0 else 0))
            else:
                put(scope, key_of('투자', '연결범위변동', name), -cash)
                if not (c.get('loss') and not c['loss']['cash']):
                    notes.append(('REVIEW', f'CF: {s} 처분대가 수취 항목(연결태그 종속처분대가) 없음, 처분 현금 감소만 표시'))
            # 지배력상실 행: 현금 처분대가 대사, 비현금 대가 REVIEW
            consol_events.loss_cf_check(m, P, s, sum(v for _, v in tagged) if tagged else None, notes)
    # 5) 지배력 유지 지분거래(consol_events): 재무활동 재분류, 종속기업 자본 변동 중 지배기업 납입·환급분 제거
    eqtx = consol_events.cf_adjust(m, P, col, order, find, key_of, put, scope, elim, notes)
    lines = []
    for kk in order:
        tot = sum(col[kk].values())
        v = tot + elim.get(kk, 0) + plx.get(kk, 0) + scope.get(kk, 0)
        lines.append(dict(act=kk[0], grp=kk[1], item=kk[2], cos={c: col[kk].get(c, 0) for c in P.scope}, sum=tot,
                          elim=elim.get(kk, 0), plx=plx.get(kk, 0), scope=scope.get(kk, 0), cons=v))
    # 활동 순서로 정렬 (같은 활동 안에서는 처음 나온 순서)
    lines.sort(key=lambda x: (ACTS.index(x['act']) if x['act'] in ACTS else 9))
    opening = sum(openings.values())
    fx = sum(fxs.values()) + sum(((eqtx or {}).get('fx_evt') or {}).values()) + fx_elim
    flows = sum(x['cons'] for x in lines)
    closing = opening + open_adj + flows + fx
    bs_cash = sum(v for a, v in cons.items() if m.acc[a]['disc'] == m.cash_disc)
    out = dict(lines=lines, cos=co_rows, opening=opening, open_adj=open_adj, fx=fx, flows=flows, closing=closing, bs_cash=bs_cash,
               acts={a: sum(x['cons'] for x in lines if x['act'] == a) for a in ACTS}, ni_line=ni_key[2], notes=notes,
               fx_cos=fxs, open_cos=openings, close_cos=closes) | ({'fx_elim': fx_elim} if fx_elim else {}) | ({'eqtx': eqtx} if eqtx is not None else {})
    if idt:
        # V20 원천: 정책 값, 목표 활동, 재분류한 회사 줄(같은 줄 내부 제거분은 자동 정합)
        out['idpol'] = dict(value=pol.values['cf_interest_dividend'], targets=idt, moved=[list(x) for x in moved],
                            tags={i['item']: i['tag'] for c in P.scope for i in m.cf[c][k] if i['tag'] in consol_policy.CF_ID_TAGS})
        if moved:
            notes.append(('INFO', f'이자·배당 현금흐름 정책({pol.values["cf_interest_dividend"]}) 재분류 {len(moved)}줄: '
                          + '; '.join(f'{c} {it} {a}활동을 {b}활동으로' for c, it, a, b in moved[:6]) + (' 외' if len(moved) > 6 else '')))
    return out
