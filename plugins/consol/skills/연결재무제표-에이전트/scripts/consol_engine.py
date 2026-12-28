# -*- coding: utf-8 -*-
"""엔진 오케스트레이션: 기준일 순서대로 조정분개, 연결정산표, 공시재무제표, CF, 롤포워드 순서로 계산해 JSON 으로 낸다.

계산은 모두 여기(와 하위 모듈)에서 하고, 엑셀은 verify_consol.py 가 exit 0 을 낸 뒤 consol_render.py 가 이 JSON 만 보고 그린다.
"""
import datetime as dt
import json

import consol_assoc
import consol_policy

from consol_common import PL, is_fy_end, r0, EQUITY
from consol_entries import period, close_state, ppe_realized, ppe_parts, ppa_rates
from consol_fs import statements, nci_expected, cta_expected, present
from consol_cf import build_cf
from consol_tax import rollforward

ONE = dt.timedelta(days=1)


def _load_carry(m, open_date):
    cj = m.carry.get(open_date)
    if not cj:
        return None
    st = dict(cj['state'])
    st['un_inv'] = {tuple(k.split('|')): v for k, v in st.get('un_inv', {}).items()}
    # 미실현 세효과 측정 세율 (이 키가 없는 구 이월 JSON 은 당기 세율로 환원: 종전과 같음)
    ut = st.get('un_tax') or {}
    st['un_tax'] = dict(inv={tuple(k.split('|')): v for k, v in (ut.get('inv') or {}).items()}, ppe=dict(ut.get('ppe') or {}))
    return st


def _dt_expected(m, P):
    out = {'PPA': 0, '미실현재고': 0, '미실현유형자산': 0, '외부차이': 0}
    for s in P.scope[1:]:
        if 'disp' in P.info[s]:
            continue
        L = P.led[s]
        c = m.co[s]
        rc = P.tr[s]['rc']
        rl = L.get('rl') or [0.0] * len(m.ppa[s])       # 비상각 항목 실현 비율 누계(U10)
        tx = ppa_rates(m, s, L)
        dtl_fc = sum((it['fvd'] * (1 - rl[i]) - L['cum_fc'][i]) * tx[i] for i, it in enumerate(m.ppa[s]))
        out['PPA'] += -r0(dtl_fc * rc)
        out['외부차이'] += L['ob_book']
    for (seller, buyer, inv, cogs), u in P.un_inv.items():
        out['미실현재고'] += r0(u * m.co[buyer]['tax'])
    for e in m.un_ppe:
        if e['no'] in P.un_ppe:
            u = ppe_parts(P, e)[2]
            out['미실현유형자산'] += r0(u * m.co[e['buyer']]['tax'])
    out['외부차이'] += consol_assoc.dt_expected(P)       # 관계기업 투자 일시적차이(U20)
    return out



def _nm(m, s):
    c = m.co[s]
    return c['code'] if c['name'] == c['code'] else f"{c['name']}({c['code']})"


def _assumed(m, cat, s, head):
    return any(a[0] == cat and a[1] == s and str(a[2]).startswith(head) for a in m.assumptions)


def open_review(m, P, opening_eq, has_carry):
    """개시 확인 표: 이월 자료 없이 재구성한 기간에 엔진이 쓴 가정을 한곳에 모은다.
    항목 dict(co, item, value, unit(amt/rate/text), basis, ask). 회계사 확인 칸 문구는 정중한 질문, 확인된 입력이면 '입력값 반영'."""
    out = []
    rec_all = getattr(P, 'recon', None) or {}
    ent = m.name

    def add(co, item, value, unit, basis, ask):
        out.append(dict(co=co, item=item, value=value, unit=unit, basis=basis, ask=ask))
    gaap = consol_policy._std(m.policy) == consol_policy.STD_GAAP
    for s in P.scope[1:]:
        rec = rec_all.get(s)
        if rec is None:
            continue
        c = m.co[s]
        nm = _nm(m, s)
        acq = c['acq'].isoformat()
        if rec['founded']:
            ask = '설립 출자가 맞는지 확인해 주시겠어요?'
            if abs(rec.get('gw', 0)) > max(m.tol, 1):
                ask = '설립 출자인데 출자금과 설립 시 자본 지분 몫이 달라 그 차이를 영업권(음수면 염가매수차익)으로 두었습니다. 차이 원인을 알려 주시겠어요?'
            add(nm, '취득 형태', '설립 출자', 'text', f'비고의 설립 표시에 따라 {acq} 출자금과 설립 시 자본을 상계했습니다. 영업권과 공정가치 차액은 두지 않았습니다', ask)
        else:
            add(nm, '취득 형태', '인수', 'text', f'{acq} 취득대가와 취득일 자본 지분 몫의 차이를 영업권으로 계산했습니다',
                '설립 출자라면 회사 시트 비고에 설립이라고 적어 주시겠어요?')
            add(nm, '취득일 영업권(음수면 염가매수차익)', rec.get('gw', 0), 'amt', '취득대가 - 취득일 식별가능 순자산 지분 몫', '영업권 금액이 취득 당시 자료와 같은지 확인해 주시겠어요?')
        if _assumed(m, '취득시 자본', s, '취득일 자본 미입력'):
            add(nm, '취득일 자본', -sum(m.acq_eq[s].values()), 'amt', '취득일 자본 자료가 없어 첫 기준일 자본으로 계산했습니다',
                f'{acq} 자본을 계정별로 알려 주시겠어요?')
        if not rec['founded']:
            if m.ppa[s]:
                pass
            elif '공정가치 차액 없음' in (c.get('memo') or ''):
                add(nm, '취득일 공정가치 차액', 0, 'amt', '비고의 회계사 판단(공정가치 차액 없음)에 따라 0 으로 계산했습니다', '입력값 반영')
            else:
                add(nm, '취득일 공정가치 차액', 0, 'amt', '취득일 공정가치 차액 자료가 없어 0 으로 계산했습니다',
                    '오래전 인수로 자료가 없다면 차액을 0 으로 둘지, 추정할지 판단해 주시겠어요? 0 으로 두시면 비고에 공정가치 차액 없음이라고 적어 주시면 됩니다')
        if c['foreign']:
            fx = rec['fx']
            if c.get('acq_rate_src') == '이력':
                add(nm, '취득일 환율', c['acq_rate'], 'rate', '자본 환율 이력의 취득일 환율', '입력값 반영')
            elif _assumed(m, '환율', s, '취득일 환율 미입력'):
                add(nm, '취득일 환율', c['acq_rate'], 'rate', '취득일 환율 자료가 없어 첫 기준일 기말환율로 계산했습니다', f'{acq} 환율을 알려 주시겠어요?')
            if fx['ro_src'] == '이력':
                add(nm, '기초 환율(전기말)', fx['ro'], 'rate', '자본 환율 이력의 전기말 환율', '입력값 반영')
            else:
                add(nm, '기초 환율(전기말)', fx['ro'], 'rate', '전기말 환율 자료가 없어 첫 기간 평균환율로 계산했습니다',
                    f'{(P.F - ONE).isoformat()} 마감환율을 알려 주시겠어요?')
            for a, x in sorted(fx['approx'].items()):
                basis = (f'{a} 취득 후 변동 중 환율 이력으로 설명되지 않은 금액(기능통화 {-x["fc"]:,.2f})을 기초 환율로 환산했습니다' if x['with_hist'] else
                         f'{a} 취득 후 변동액(기능통화 {-x["fc"]:,.2f})을 연도별 환율 이력 없이 기초 환율로 환산했습니다')
                add(nm, f'{a} 역사적 환산', -x['krw'], 'amt', basis, '연도별 증감액과 그때 환율을 알려 주시겠어요?')
            for a, x in sorted(fx['by_hist'].items()):
                add(nm, f'{a} 역사적 환산', -x['krw'], 'amt', f'자본 환율 이력 {x["n"]}행으로 환산했습니다', '입력값 반영')
            add(nm, '개시 해외사업환산손익(100% 기준)', -rec['cta'], 'amt', '기초 순자산 x 기초 환율 - 자본 역사적 원화 합계',
                '전기 연결 자료가 있으면 같은 금액인지 확인해 주시겠어요?')
        if rec['early']:
            evs = rec.get('events') or []
            if evs:
                w_auto = [e for e in evs if e['w_src'] == '일할']
                add(nm, '취득 이후 첫 기간 전 지분 변동', f'{len(evs)}건 반영', 'text',
                    '이벤트일 순자산은 취득일부터 기초까지 자본 변동을 '
                    + ('일수로 나눠 계산했습니다' if w_auto else '입력한 손익 비율로 나눠 계산했습니다'),
                    '이벤트일까지 손익 비율을 알려 주시겠어요?' if w_auto else '입력값 반영')
            else:
                add(nm, '취득 이후 첫 기간 전 지분 변동', f'{rec["early"]}건', 'text', rec.get('ev_why') or '재구성 범위 밖',
                    '전기 연결 이월 자료를 알려 주시겠어요?')
        else:
            add(nm, '취득 이후 첫 기간 전 지분 변동', '없음으로 계산', 'text', '지분변동 이력이 없어 취득일 지분율이 기초까지 이어졌다고 보았습니다',
                f'{acq}부터 {(P.F - ONE).isoformat()}까지 추가취득, 처분, 증자가 있었는지 알려 주시겠어요?')
        life = consol_policy.gw_amort_months(m.policy, s)
        if not life and not gaap and rec.get('gw', 0) > 0:
            imp0 = (m.gw_imp0 or {}).get(s)
            add(nm, '첫 기간 전 영업권 손상 누계', imp0 or 0, 'amt', '입력한 손상 누계를 개시분개에 넣었습니다' if imp0 is not None else
                '첫 기간 전 손상 자료가 없어 0 으로 계산했습니다', '입력값 반영' if imp0 is not None else '전기까지 인식한 영업권 손상차손이 있으면 금액을 알려 주시겠어요?')
        oc_in = m.open_eq_in.get(s) or {}
        oci0 = {a: -v for a, v in P.info[s]['open']['fc'].items() if m.acc[a]['type'] == '자본-OCI누계' and abs(v) >= 0.5 and a != m.A['CTA']}
        for a, v in sorted(oci0.items()):
            add(nm, f'{a} 첫 기간 기초 금액(기능통화)', v, 'amt', '입력한 전기말 금액을 썼습니다' if a in oc_in else '전기말 금액 자료가 없어 기말 금액을 기초로 두었습니다',
                '입력값 반영' if a in oc_in else f'{(P.F - ONE).isoformat()} 금액을 알려 주시겠어요?')
        if c['ob']:
            add(nm, '투자 일시적차이 이연법인세 전기말 잔액(부채 +)', c.get('ob_open', 0), 'amt', '입력한 전기말 잔액을 썼습니다' if 'ob_open' in c else
                '전기말 잔액 자료가 없어 0 에서 시작해 누적액을 당기에 인식했습니다', '입력값 반영' if 'ob_open' in c else '전기말 연결의 투자 일시적차이 이연법인세 잔액을 알려 주시겠어요?')
        if life and rec.get('gw', 0) > 0:
            add(nm, '영업권 누적 상각(기초까지)', rec['gw_amort'], 'amt',
                f'내용연수 {life // 12}년{" " + str(life % 12) + "개월" if life % 12 else ""}, 취득일부터 기초까지 {rec.get("gw_am_m") or 0}개월 정액 상각했습니다',
                '내용연수와 상각 시작일이 맞는지 확인해 주시겠어요?')
        elif gaap and rec.get('gw', 0) > 0:
            add(nm, '영업권 누적 상각(기초까지)', 0, 'amt', '영업권 내용연수가 없어 상각하지 않았습니다', '영업권 내용연수를 알려 주시겠어요?')
    if not out:
        return out
    if opening_eq is None:
        add(ent, '연결 기초 자본', '기말에서 역산', 'text', '전기말 연결 자본 자료가 없어 자본변동표 기초를 기말에서 거꾸로 계산했습니다',
            '전기말 연결 자본(공시계정별, 비지배지분)을 알려 주시겠어요?')
    if not has_carry:
        open_u = [e for e in m.un_inv[P.k] if e.get('open')]
        if open_u:
            add(ent, '전기말 내부 재고 미실현이익', sum(r0(e['open']) for e in open_u), 'amt', '입력한 기초 미실현이익으로 개시분개를 만들었습니다', '입력값 반영')
        else:
            add(ent, '전기말 내부 재고 미실현이익', 0, 'amt', '기초 미실현이익 입력이 없어 0 으로 계산했습니다',
                f'{(P.F - ONE).isoformat()} 연결실체 내부에서 사 온 재고가 남아 있었는지 알려 주시겠어요?')
        if not m.un_ppe:
            add(ent, '전기말 이전 내부 자산 매매', '없음으로 계산', 'text', '내부 자산 매매 이력이 없어 미실현이익을 두지 않았습니다',
                '이전에 연결실체 안에서 유형자산이나 무형자산을 사고판 일이 있었는지 알려 주시겠어요?')
    if len(set(m.fy_start)) == 1:
        add(ent, '비교 전기 연결', '작성하지 않음', 'text', '이번 실행은 한 회계연도만 계산했습니다',
            '비교 표시할 전기도 연결 기준으로 작성하려면 전기말 시산표를 함께 알려 주시겠어요?')
    return out


def compute(m):
    results = []
    states = {}
    for k in range(m.K):
        F = m.fy_start[k]
        open_date = F - ONE
        st = states.get(open_date) or _load_carry(m, open_date)
        P = period(m, k, st)
        cons = {}
        for code in P.scope:
            for a, v in P.tr[code]['krw'].items():
                cons[a] = cons.get(a, 0) + v
        for e in P.E:
            cons[e['acct']] = cons.get(e['acct'], 0) + e['amt']
        for a in cons:
            if a not in m.acc:
                m.ensure(a, '자산')
        # 개시 자본(자본변동표): 직전 회계연도말 상태 > 04 개시자본 > 역산
        if st and st.get('cons_eq'):
            opening_eq = dict(st['cons_eq'])
            # 구 이월 JSON 영업권 상각 따라잡기(consol_entries.period): 기초 이익잉여금을 같은 금액 낮춘다
            catch = sum(P.info[s].get('gw_catchup', 0) for s in P.scope[1:])
            if catch:
                re_d = m.acc[m.A['RE']]['disc']
                opening_eq[re_d] = opening_eq.get(re_d, 0) - catch
        elif k in m.open_equity:
            opening_eq = dict(m.open_equity[k])
        else:
            opening_eq = None
            m.assumptions.append(('자본변동표', f'기준일{k + 1}', '기초 연결자본 미입력, 기말에서 역산 (자본변동표 대사 무의미)', '-'))
            m.requests.append((f'기준일{k + 1} 기초 연결자본(공시계정별, 비지배지분)', '04_전기연결 개시자본 누락'))
        parent_open = (st or {}).get('parent_eq')
        fs = statements(m, P, cons, opening_eq, parent_open)
        fv = present(m, fs)
        if fv is not None:
            fs['form'] = fv
        cf = build_cf(m, P, cons)
        dt_rf = rollforward(P.E, m, k, _dt_expected(m, P))
        res = dict(k=k, date=P.d.isoformat(), label=m.labels[k], fy=P.fy, fy_start=F.isoformat(), scope=P.scope,
                   tr={c: dict(krw=P.tr[c]['krw'], rows=P.tr[c]['rows'], ni=P.tr[c]['ni'], ni_fc=P.tr[c]['ni_fc'], cta=P.tr[c]['cta'],
                               cta_open=P.tr[c]['cta_open'], rc=P.tr[c]['rc'], ra=P.tr[c]['ra'], ro=P.tr[c]['ro'], fc=P.tr[c]['fc'])
                       for c in P.scope},
                   entries=P.E, cons=cons, fs=fs, cf=cf, dt_rf=dt_rf,
                   nci_exp=nci_expected(m, P), cta_exp=cta_expected(m, P),
                   info={s: {kk: v for kk, v in P.info[s].items() if kk != 'open'} | {'open_src': P.info[s]['open']['src']}
                         for s in P.scope[1:]},
                   led={s: P.led[s] for s in P.scope[1:]}, up_bal=P.up_bal, un_inv={'|'.join(k_): v for k_, v in P.un_inv.items()},
                   un_ppe=P.un_ppe, checks=P.checks, carry_used=bool(st) and st is not states.get(open_date),
                   state_src=('이월(같은 실행)' if states.get(open_date) else ('04_전기연결' if st else '없음/재구성')))
        if getattr(P, 'mt', None) is not None:
            res['mt'] = P.mt              # 다단계 지배구조 대사 원천(V24), 소유관계 시트가 있는 실행만
        if getattr(P, 'eqtx', None) is not None:
            res['eqtx'] = P.eqtx          # 지분변동 자본거래 차액 누계(V18), 이벤트가 있는 실행만
        if consol_assoc.active(m):
            res['assoc'] = P.asc          # 관계기업 지분법 내역(V22), 관계기업이 있는 실행만
        rfx = {s_: dict(events=r_.get('events') or [], event_rate=(r_.get('fx') or {}).get('event_rate') or {},
                        open_less=r_.get('open_less') or {})
               for s_, r_ in (getattr(P, 'recon', None) or {}).items()
               if (m.co[s_]['foreign'] and r_.get('events')) or r_.get('open_less') or (r_.get('fx') or {}).get('event_rate')}
        if rfx:
            res['recon_fx'] = rfx         # M21 재구성 근거(해외 첫 기간 전 지분변동 구간, 이벤트일 환율 자본, 기초 금액 되돌림). 렌더 수식 선택용, 해당 회사가 있는 실행만
        oc = open_review(m, P, opening_eq, bool(st))
        if oc:
            res['open_chk'] = oc          # 개시 확인 표(재구성한 기간만)
        if getattr(P, 'un_ppe_x', None):
            res['un_ppe_x'] = P.un_ppe_x  # M20 내부 유형자산 추가 조정(있는 실행만)
        if getattr(P, 'ic_rows', None):
            res['ic_rows'] = P.ic_rows    # 내부충당금·사채·리스 대사 원천(V40), 해당 시트가 있는 실행만
        if getattr(P, 'net_rows', None):
            res['tax_net'] = P.net_rows   # 같은 회사 법인세 상계 표시 원천(설정에서 켠 실행만)
        results.append(res)
        if is_fy_end(P.d, m.sm):
            cst = close_state(m, P)
            cst['cons_eq'] = {x['disc']: x['amt'] for x in fs['bs'] if x['sec'] == '자본' and not x.get('nci')}
            cst['cons_eq']['비지배지분'] = fs['ce']['close_nci']
            pb = dict(m.bal[m.parent][k])
            ni_p = sum(v for a, v in pb.items() if m.acc[a]['type'] in PL)
            pb[m.A['RE']] = pb.get(m.A['RE'], 0) + ni_p
            cst['parent_eq'] = {a: v for a, v in pb.items() if m.acc[a]['type'] in EQUITY}
            states[P.d] = cst
    return results, states


def carry_json(m, st):
    """다음 연도 04_전기연결 에 넣을 연결이월 JSON."""
    x = dict(st)
    x['un_inv'] = {'|'.join(k): v for k, v in st.get('un_inv', {}).items()}
    ut = st.get('un_tax') or {}
    x['un_tax'] = dict(inv={'|'.join(k): v for k, v in (ut.get('inv') or {}).items()}, ppe=dict(ut.get('ppe') or {}))
    return dict(fy_end=st['fy_end'], entity=m.name, version='v1', state=x)


def dumps(obj):
    def default(o):
        if isinstance(o, (dt.date, dt.datetime)):
            return o.isoformat()
        if isinstance(o, tuple):
            return list(o)
        if isinstance(o, set):
            return sorted(o)
        raise TypeError(type(o))
    return json.dumps(obj, ensure_ascii=False, indent=1, default=default)
