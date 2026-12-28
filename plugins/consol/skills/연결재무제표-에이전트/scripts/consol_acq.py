# -*- coding: utf-8 -*-
"""취득 회계 보강(작업 단위 U15): 이전대가 구성, 자본화된 취득관련원가, 조건부대가, 측정기간 조정, 취득 전 결의 배당.

시트가 없으면 아무것도 하지 않는다(결과 불변).

입력
  00_연결구조 취득대가 시트(HEAD)        종속기업 x 구성 한 행. 구성 = 현금/지분/비현금자산/조건부대가(취득일 공정가치, 이전대가)
                                          취득관련원가(지배기업 장부 투자주식에 자본화된 금액), 취득전배당(취득일 전 결의, 종속 장부 미계상, 기능통화)
                                          이전대가 구성 합계 = 회사 시트 취득대가(공란이면 합계로 채움, 다르면 V01)
  00_연결구조 조건부대가 시트(CHEAD)      종속기업 x 기준일 행: 기말 공정가치(부채 분류, 정산 후 잔액), 지배기업 장부 투자주식 중 조건부대가 금액
  03_PPA 측정기간조정 시트(MHEAD)         PPA 항목별 잠정 공정가치 차액과 확정일. PPA 시트 금액은 확정 금액

처리
  취득관련원가 AC: 연결에서 취득 회계기간 비용(K-IFRS 제1103호 문단 53, 일반기업회계기준 제12장 문단 12.37, 두 기준 같음).
    차) 취득관련원가 AC / 대) 투자주식 AC (이후 연도 개시 이익잉여금). 현금흐름은 투자활동 취득대가에서 영업활동으로.
    현금 지급액 칸(취득대가 시트 끝 칸)이 있으면 지급액만 옮기고, 미지급분은 영업활동 비현금 조정(부채 증가)으로 되돌린다. 공란이면 전액 지급으로
    계산하고 REVIEW(취득대가 현금 유출에서 거꾸로 낸 지급액과 다르면 그 금액을 함께 보인다)
  조건부대가: 취득일 공정가치 FV0 는 이전대가(제1103호 문단 39, 40, 제12장 문단 12.29). 부채 분류는 매 기말 공정가치 FV_t,
    변동은 당기손익(제1103호 문단 58(2), 일반기업회계기준 제12장 문단 12.38 은 제6장·제14장, 엔진 당기손익 + REVIEW).
    자본 분류는 재측정하지 않는다(문단 58(1), 12.38 ⑴).
    지배기업 장부(투자주식 중 조건부대가 B_t, 부채 계정 잔액 L_t)를 연결 금액으로 맞추는 분개를 기준일마다 새로 만든다(이월 안 함):
      투자주식 -(B_t - FV0), 부채 -(FV_t - L_t), 누적 차이 X_t = (B_t - FV0) + (FV_t - L_t) 중 직전 회계연도말 X 는 개시 이익잉여금,
      나머지는 당기 평가손익(비현금, CF 손익조정)
  측정기간 조정: 확정 금액으로 취득일부터 다시 계산(제1103호 문단 45, 49, 제12장 문단 12.34, 12.36). 확정일은 취득일부터 1년 이내(넘으면 V01).
    전기 이월(잠정 금액)로 시작하는 기간은 잠정과 확정 재구성의 차이를 개시분개(측정기간조정)로 넣고 보조원장을 확정 금액으로 바꾼다.
    확정일 전 기준일은 비교표시 재작성 대상으로 표시(검증 시트 INFO, 결과 info mpa)
  취득 전 결의 배당 D0(KC-NCI-008, 기준서 명문 없음): 취득일 비지배지분 = n x (순자산 FV - D0) + D0, 지급(배당 구분 취득전) 시 비지배지분 D0 차감
"""
import datetime as dt

import consol_policy
from consol_common import r0, s_, n_, to_date

SHEET = '취득대가'
CSHEET = '조건부대가'
MSHEET = '측정기간조정'
HEAD = ['회사코드(종속기업)', '구성(현금/지분/비현금자산/조건부대가/취득관련원가/취득전배당)',
        '금액(표시통화 취득일 공정가치. 취득관련원가 = 지배 장부 투자주식에 자본화된 금액, 취득전배당 = 종속 장부 미계상 결의액·기능통화)',
        '조건부대가 분류(부채/자본)', '계정(조건부대가 = 지배기업 장부 부채·자본 계정, 취득관련원가 = 연결 비용 계정, 공란 = 기본)',
        '조건부대가 평가손익 계정(공란 = 조건부대가평가손익)', '비고',
        '취득관련원가 중 취득 회계연도 현금 지급액(표시통화, 공란 = 전액 지급으로 계산)']
CHEAD = ['회사코드(종속기업)', '기준일 번호', '조건부대가 기말 공정가치(표시통화, 부채 분류, 정산 후 잔액)',
         '지배기업 장부 투자주식 중 조건부대가 금액(공란 = 취득일 공정가치)', '비고']
MHEAD = ['회사코드', '항목(PPA 시트 항목명)', '잠정 공정가치 차액(기능통화, 직전 보고에 쓴 금액)', '확정일(측정기간 조정일, 취득일부터 1년 이내)', '비고']
NUMCOLS = (3, 8)
CNUMCOLS = (3, 4)
MNUMCOLS = (3,)
MDATECOLS = (4,)
KIND_AC = '취득관련원가'
KIND_CC = '조건부대가'
KIND_MP = '측정기간조정'
NO_CARRY = (KIND_CC,)
CONS_PARTS = ('현금', '지분', '비현금자산', '조건부대가')


def _blank(v):
    return v is None or s_(v) == ''


def active(m, s=None):
    x = getattr(m, 'acqx', None) or {}
    return bool(x) if s is None else s in x


def parse(raw, m):
    m.acqx = {}
    m.cc_rows = {}
    m.mpa = {}
    rows = [r for r in raw.get(SHEET, []) if s_(r[0])]
    crow = [r for r in raw.get(CSHEET, []) if s_(r[0])]
    mrow = [r for r in raw.get(MSHEET, []) if s_(r[0])]
    for k in range(m.K):
        for d in m.div[k]:
            if d['cls'] == '취득전' and not any(s_(r[0]) == d['payer'] and s_(r[1]).replace(' ', '').startswith('취득전') for r in rows):
                m.errors.append(f'배당: 기준일{k + 1} {d["payer"]} 취득전 배당 행인데 취득대가 시트 취득전배당 행이 없음')
    if not (rows or crow or mrow):
        return
    E = m.errors
    for r in rows:
        r = list(r) + [None] * (len(HEAD) - len(r))
        s = s_(r[0])
        if s not in m.subs:
            E.append(f'취득대가: 회사코드 {s} 가 회사 시트의 종속기업이 아님')
            continue
        x = m.acqx.setdefault(s, dict(parts={}, cc=None, ac=0.0, ac_acct='', d0=0.0))
        kind = s_(r[1]).replace(' ', '')
        v = n_(r[2])
        if kind in ('현금', '지분', '비현금자산'):
            x['parts'][kind] = x['parts'].get(kind, 0.0) + v
        elif kind == '조건부대가':
            if x['cc'] is not None:
                E.append(f'취득대가: {s} 조건부대가 행이 둘 이상')
                continue
            cls = '자본' if s_(r[3]).startswith('자본') else ('부채' if s_(r[3]).startswith('부채') or _blank(r[3]) else None)
            if cls is None:
                E.append(f'취득대가: {s} 조건부대가 분류 "{s_(r[3])}" 는 부채 또는 자본')
                continue
            acct = s_(r[4]) or ('조건부대가부채' if cls == '부채' else '조건부대가(자본)')
            pl = s_(r[5]) or consol_policy.CC_PL_ACCT
            x['cc'] = dict(fv0=v, cls=cls, acct=acct, pl=pl)
            x['parts']['조건부대가'] = v
        elif kind.startswith('취득관련원가'):
            x['ac'] += v
            if not _blank(r[7]):
                if not 0 <= n_(r[7]) <= v + 0.5:
                    E.append(f'취득대가: {s} 취득관련원가 현금 지급액 {n_(r[7]):,.0f} 은 0 이상 취득관련원가 {v:,.0f} 이하')
                x['ac_paid'] = x.get('ac_paid', 0.0) + n_(r[7])
            else:
                x['ac_paid_blank'] = True
            x['ac_acct'] = s_(r[4]) or x['ac_acct'] or consol_policy.ACQ_COST_ACCT
        elif kind.startswith('취득전'):
            x['d0'] += v
        else:
            E.append(f'취득대가: {s} 구성 "{s_(r[1])}" 는 현금/지분/비현금자산/조건부대가/취득관련원가/취득전배당 중 하나')
    for s, x in m.acqx.items():
        c = m.co[s]
        tot = sum(x['parts'].values())
        if x['parts']:
            if not c['cons']:
                c['cons'] = tot
                m.assumptions.append(('취득대가', s, '회사 시트 취득대가 공란: 취득대가 시트 이전대가 구성 합계로 채움', tot))
            elif abs(c['cons'] - tot) > max(m.tol, 1):
                E.append(f'취득대가: {s} 이전대가 구성 합계 {tot:,.0f} 이 회사 시트 취득대가 {c["cons"]:,.0f} 와 다름')
        if x['ac'] < 0 or x['d0'] < 0:
            E.append(f'취득대가: {s} 취득관련원가·취득전배당은 0 이상')
        if x['ac']:
            m.ensure(x['ac_acct'], '비용', x['ac_acct'] if x['ac_acct'] != consol_policy.ACQ_COST_ACCT else '판매비와관리비')
        cc = x['cc']
        if cc:
            t = (m.acc.get(cc['acct']) or {}).get('type')
            want = '부채' if cc['cls'] == '부채' else '자본-기타'
            if t is None:
                m.ensure(cc['acct'], want, cc['acct'])
            elif t != want:
                E.append(f'취득대가: {s} 조건부대가 계정 {cc["acct"]} 유형 {t} 이 분류({cc["cls"]})와 다름')
            if cc['cls'] == '부채':
                if cc['pl'] not in m.acc:
                    m.ensure(cc['pl'], '비용', '기타비용', role='기타비용')
        bad = []
        if x['d0'] and c['foreign']:
            bad.append('해외 종속기업 취득전배당')
        if cc and c['disp']:
            bad.append('조건부대가와 처분')
        if getattr(m, 'st', None):
            bad.append('소유관계 시트(다단계)')
        if s in (getattr(m, 'steps', None) or {}):
            bad.append('단계취득')
        if x['d0'] and s in (getattr(m, 'pref', None) or {}):
            bad.append('취득전배당과 우선주 시트')
        if bad:
            E.append(f'취득대가: {s} {", ".join(bad)} 동시 사용은 범위 밖')
        c['acqx'] = dict(cons=c['cons'], parts=dict(x['parts']), ac=x['ac'], ac_acct=x['ac_acct'], d0=x['d0'],
                         cc=dict(cc) if cc else None)
        if 'ac_paid' in x:
            if x.get('ac_paid_blank'):
                E.append(f'취득대가: {s} 취득관련원가 행이 여럿이면 현금 지급액 칸을 모두 채우거나 모두 비움')
            c['acqx']['ac_paid'] = x['ac_paid']        # 입력이 있을 때만(기준선 해시 유지)
    for r in crow:
        r = list(r) + [None] * (len(CHEAD) - len(r))
        s = s_(r[0])
        k = int(n_(r[1])) - 1
        x = m.acqx.get(s)
        if not x or not x['cc']:
            E.append(f'조건부대가: {s} 는 취득대가 시트 조건부대가 행이 있는 종속기업이 아님')
            continue
        if not 0 <= k < m.K:
            E.append(f'조건부대가: {s} 기준일 번호 {s_(r[1])} 범위 밖')
            continue
        if (s, k) in m.cc_rows:
            E.append(f'조건부대가: {s} 기준일{k + 1} 행 중복')
            continue
        if x['cc']['cls'] == '자본' and not _blank(r[2]):
            m.assumptions.append(('조건부대가', s, '자본 분류 조건부대가는 재측정하지 않음(기말 공정가치 입력 무시)', n_(r[2])))
        m.cc_rows[(s, k)] = dict(fv=None if _blank(r[2]) else n_(r[2]), book=None if _blank(r[3]) else n_(r[3]))
    for r in mrow:
        r = list(r) + [None] * (len(MHEAD) - len(r))
        s, item = s_(r[0]), s_(r[1])
        if s not in m.subs:
            E.append(f'측정기간조정: 회사코드 {s} 가 회사 시트의 종속기업이 아님')
            continue
        idx = [i for i, it in enumerate(m.ppa[s]) if it['item'] == item]
        if len(idx) != 1:
            E.append(f'측정기간조정: {s} 항목 {item} 이 PPA 시트에 없거나 같은 이름이 여럿(확정 금액 행을 PPA 시트에 둠)')
            continue
        d = to_date(r[3])
        c = m.co[s]
        if d is None or (c['acq'] and not (c['acq'] <= d <= _plus_year(c['acq']))):
            E.append(f'측정기간조정: {s} {item} 확정일 {s_(r[3])} 이 취득일부터 1년 안이 아님(측정기간 경과 후 변경은 오류수정, '
                     'K-IFRS 제1103호 문단 45, 50, 일반기업회계기준 제12장 문단 12.34)')
            continue
        x = m.mpa.setdefault(s, dict(prov={}, date=d))
        if d != x['date']:
            E.append(f'측정기간조정: {s} 확정일이 항목마다 다름(한 번의 확정만 지원)')
            continue
        x['prov'][idx[0]] = n_(r[2])
    for s, x in m.mpa.items():
        c = m.co[s]
        bad = []
        if c['foreign']:
            bad.append('해외 종속기업')
        if getattr(m, 'st', None):
            bad.append('소유관계 시트(다단계)')
        if s in (getattr(m, 'events', None) or {}) or s in (getattr(m, 'steps', None) or {}):
            bad.append('지분변동·단계취득')
        if any(it.get('real') for it in m.ppa[s]):
            bad.append('PPA실현')
        if s in (getattr(m, 'pref', None) or {}):
            bad.append('우선주 시트')
        if bad:
            E.append(f'측정기간조정: {s} {", ".join(bad)} 동시 사용은 범위 밖')
        c['mpa'] = dict(date=x['date'].isoformat(), prov={m.ppa[s][i]['item']: v for i, v in x['prov'].items()})


def _plus_year(d):
    try:
        return d.replace(year=d.year + 1)
    except ValueError:
        return d.replace(year=d.year + 1, day=28)


def prov_ppa(m, s):
    """잠정 금액 PPA 목록(확정 목록의 사본에서 공정가치 차액만 잠정 금액으로)."""
    out = []
    for i, it in enumerate(m.ppa[s]):
        x = dict(it)
        if i in m.mpa[s]['prov']:
            x['fvd'] = m.mpa[s]['prov'][i]
        out.append(x)
    return out


# ------------------------------------------------------------------ 취득시점(consol_entries.acquisition)
def nci_extra(m, s):
    """취득 전 결의 배당 D0(종속 장부 미계상): 취득일 비지배지분 가산액 (1 - n) x D0 (영업권 = 대가 - (1 - n) x (FV - D0))."""
    x = m.acqx.get(s)
    if not x or not x['d0']:
        return 0.0
    return (1 - m.co[s]['nci']) * x['d0']


def acq_cost_lines(P, s, sec, tag):
    """자본화된 취득관련원가를 투자주식에서 떼어 비용(취득 회계기간) 또는 이익잉여금(재구성 개시)으로."""
    m = P.m
    x = m.acqx.get(s)
    if not x:
        return
    if x['d0']:
        P.led[s]['d0'] = x['d0']          # 지급 전 비지배지분 독립식 가산((1 - n) x D0)
    if not x['ac']:
        return
    c = m.co[s]
    ac = r0(x['ac'])
    acct = x['ac_acct'] if sec == '취득시점' else m.A['RE']
    memo = f'{c["name"]} 취득관련원가(지배기업 장부 투자주식 자본화분) 비용 처리'
    P.add(s, sec, KIND_AC, memo, acct, ac, '취득 회계기간 비용(K-IFRS 제1103호 문단 53, 일반기업회계기준 제12장 문단 12.37)', tag=tag)
    P.add(s, sec, KIND_AC, memo, c['inv_acct'], -ac, '투자주식 자본화분 제거', tag=tag)
    if sec == '취득시점':
        P.info[s]['acq_cost'] = ac
        if 'ac_paid' in x:
            P.info[s]['acq_cost_paid'] = r0(x['ac_paid'])


# ------------------------------------------------------------------ 조건부대가(기준일마다 새로)
def contingent(P, s, tag_open, tag_cur):
    m = P.m
    x = m.acqx.get(s)
    if not x or not x['cc']:
        return
    cc = x['cc']
    c = m.co[s]
    L = P.led[s]
    k = P.k
    row = m.cc_rows.get((s, k)) or {}
    fv0 = cc['fv0']
    B = row.get('book') if row.get('book') is not None else fv0
    pb = m.bal[m.parent][k]
    Lb = -pb.get(cc['acct'], 0)          # 지배기업 장부 잔액(부채·자본 정상잔액 +)
    prev = L.get('cc')
    if c['acq'] >= P.F:
        prev = dict(B=fv0, FV=fv0, L=fv0, X=0.0)
    elif prev is None:
        prev = None
    if cc['cls'] == '자본':
        d = r0(B - fv0)
        if d:
            memo = f'{c["name"]} 조건부대가(자본 분류) 지배기업 장부 투자주식 차이'
            P.add(s, '당기', KIND_CC, memo, c['inv_acct'], -d, '투자주식 = 취득일 공정가치', tag=tag_cur)
            P.add(s, '당기', KIND_CC, memo, cc['acct'], d, '자본 분류 조건부대가는 재측정하지 않음', tag=tag_cur)
            P.checks.append((f'{s} 조건부대가(자본 분류): 지배기업 장부 투자주식 중 조건부대가 {B:,.0f} 이 취득일 공정가치 {fv0:,.0f} 와 다름. '
                             '자본 분류는 재측정하지 않으므로(K-IFRS 제1103호 문단 58(1)) 차이를 자본 계정으로 되돌림, 지배기업 장부 확인', d, 'REVIEW'))
        P.info[s]['cc'] = dict(cls='자본', fv0=fv0, B=B, L=Lb, FV=fv0, X=0, X_prev=0, pl=0)
        return
    FV = row.get('fv')
    if FV is None:
        FV = prev['FV'] if prev else fv0
        P.checks.append((f'{s} 조건부대가 기준일{k + 1} 기말 공정가치 미입력: 직전 금액 {FV:,.0f} 유지(조건부대가 시트 입력)', FV, 'REVIEW'))
    X = (B - fv0) + (FV - Lb)
    if prev is None:
        P.checks.append((f'{s} 조건부대가: 직전 회계연도말 자료(이월) 없음. 지배기업 장부와의 누적 차이 {X:,.0f} 을 전액 기초 이익잉여금으로 둠(당기 평가손익 0 가정)',
                         X, 'REVIEW'))
        prev = dict(B=B, FV=FV, L=Lb, X=X)
    memo = f'{c["name"]} 조건부대가(부채 분류) 연결 금액 조정'
    # 개시: 직전 회계연도말 차이
    o_inv, o_liab = -r0(prev['B'] - fv0), -r0(prev['FV'] - prev['L'])
    if o_inv or o_liab:
        P.add(s, '개시', KIND_CC, memo, c['inv_acct'], o_inv, '직전 회계연도말 투자주식 차이', tag=tag_open)
        P.add(s, '개시', KIND_CC, memo, cc['acct'], o_liab, '직전 회계연도말 공정가치 - 장부', tag=tag_open)
        P.add(s, '개시', KIND_CC, memo, m.A['RE'], -(o_inv + o_liab), '직전 회계연도말까지 연결 평가손익 누계 차이', tag=tag_open)
    c_inv = -r0(B - fv0) - o_inv
    c_liab = -r0(FV - Lb) - o_liab
    pl = -(c_inv + c_liab)
    if c_inv or c_liab:
        P.add(s, '당기', KIND_CC, memo, c['inv_acct'], c_inv, f'투자주식 중 조건부대가 {B:,.0f} - 취득일 공정가치 {fv0:,.0f}', tag=tag_cur)
        P.add(s, '당기', KIND_CC, memo, cc['acct'], c_liab, f'기말 공정가치 {FV:,.0f} - 지배기업 장부 {Lb:,.0f}', tag=tag_cur)
        P.add(s, '당기', KIND_CC, memo, cc['pl'], pl, '조건부대가 공정가치 변동(연결 - 지배기업 장부 인식분)', tag=tag_cur, cf=cc['pl'])
    if not consol_policy.cc_liability_to_pl(m.policy):
        P.checks.append((f'{s} 조건부대가(부채) 공정가치 변동을 당기손익으로 계산. 일반기업회계기준 제12장 문단 12.38: 제6장 금융상품이면 당기손익 또는 '
                         '기타포괄손익, 아니면 제14장. 분류 확인', pl, 'REVIEW'))
    P.info[s]['cc'] = dict(cls='부채', fv0=fv0, B=B, L=Lb, FV=FV, X=X, X_prev=prev['X'], pl=pl, FV_prev=prev['FV'])
    L['cc'] = dict(B=B, FV=FV, L=Lb, X=X)


# ------------------------------------------------------------------ 측정기간 조정 정보
def mpa_info(P, s, gw_final, gw_prov, nci_final, nci_prov, restated_open=None):
    m = P.m
    x = m.mpa[s]
    rows = []
    for i, v in sorted(x['prov'].items()):
        it = m.ppa[s][i]
        rows.append(dict(item=it['item'], prov=v, final=it['fvd'], delta=it['fvd'] - v, tax=it['tax']))
    d = P.d
    P.info[s]['mpa'] = dict(date=x['date'].isoformat(), rows=rows, gw_prov=gw_prov, gw_final=gw_final, nci_prov=nci_prov,
                            nci_final=nci_final, restated=d < x['date'], open=restated_open)
