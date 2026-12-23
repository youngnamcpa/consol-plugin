# -*- coding: utf-8 -*-
"""연결 이연법인세.

다루는 일시적차이 (연결에서 새로 생기는 것만. 회사별 이연법인세는 각 사 정산표에 이미 있음)
  1. PPA 공정가치 차액: 종속기업 세율(해외는 그 나라 세율). 취득 시 이연법인세부채, 상각에 따라 소멸
  2. 내부거래 미실현손익(재고·유형자산): 그 자산을 보유한 매입회사 세율. 차감할 일시적차이
  3. 종속기업 투자 일시적차이(외부차이): 회사 시트에서 인식 Y 인 종속기업만. 연결 장부금액 - 세무기준액
     장부금액 = 지분율 x (종속기업 순자산 + FV차액 순액 - 상향 미실현 순액) + 영업권 - 하향 미실현 차감액(정책)
     하향 미실현 차감액: 정책 outside_basis_downstream. none(기본) 0, pretax 기말 하향 미실현 잔액, after_tax 매입회사 세율 세효과 차감 후.
     K-IFRS 제1012호 문단 38 은 "영업권의 장부금액을 포함하여 순자산 중 지배기업의 지분"만 정하고 하향 미실현은 정하지 않는다(정책 선택).
     당기 변동 중 지배기업 몫 기타포괄손익 변동에 대한 부분은 기타포괄손익, 나머지는 법인세비용
영업권 최초 인식분에는 이연법인세를 인식하지 않는다.
"""
import consol_policy
from consol_common import r0

DT_KINDS = ('PPA상각', '투자자본상계', '환산', '미실현재고', '미실현유형자산', '외부차이이연법인세', '처분', '수기조정')
CATS = {'PPA': ('투자자본상계', 'PPA상각', '환산'), '미실현재고': ('미실현재고',), '미실현유형자산': ('미실현유형자산',),
        '외부차이': ('외부차이이연법인세',)}


def dt(base, rate):
    return r0(base * rate)


def outside_basis_target(ca, base, rate):
    """외부차이 이연법인세 부호 금액(대변 -). 가산할 차이(장부금액 > 세무기준액)면 이연법인세부채."""
    return -r0((ca - base) * rate)


def ob_downstream(P, s):
    """종속기업 s 투자 장부금액에서 뺄 하향 미실현 금액(정책 outside_basis_downstream). 지배기업이 판매, s 가 매입한
    재고(P.un_inv)와 유형자산(m.un_ppe, 실현 누계 차감)의 기말 잔액. 하향은 지배기업 전액 부담이라 지분율을 곱하지 않는다.
    정책 공란이고 하향 미실현이 있으면 차감하지 않고(종전 동작) 검토 항목을 남긴다."""
    from consol_entries import ppe_realized     # 순환 import 회피(호출 시점에는 이미 로드됨)
    m = P.m
    pol, given = consol_policy.ob_downstream(getattr(m, 'policy', None))
    gross = net = 0
    for key, u in P.un_inv.items():
        if key[0] == m.parent and key[1] == s and u:
            t = P.un_tax.get('inv', {}).get(key, m.co[s]['tax'])
            gross += u
            net += u - dt(u, t)
    for e in m.un_ppe:
        if e['seller'] == m.parent and e['buyer'] == s and e['no'] in P.un_ppe:
            u = r0(e['price'] - e['bv']) - ppe_realized(e, P.un_ppe[e['no']])
            if u:
                t = P.un_tax.get('ppe', {}).get(e['no'], m.co[s]['tax'])
                gross += u
                net += u - dt(u, t)
    amt = {'pretax': gross, 'after_tax': net}.get(pol, 0)
    P.info.setdefault(s, {})['ob_down'] = dict(policy=pol, gross=gross, net=net, deducted=amt)
    if gross and not given:
        P.checks.append((f'{s} 투자 일시적차이: 하향 미실현 {gross:,.0f}(세후 {net:,.0f}) 을 장부금액에서 차감하지 않음(정책 공란, 기본 none). '
                         '차감하려면 정책 outside_basis_downstream 을 pretax 또는 after_tax 로 입력', gross, 'INFO'))
    return amt


def rollforward(entries, m, k, expected):
    """이연법인세 롤포워드: 범주별 기초 + 취득 + 당기손익 + 기타포괄손익 + 환산 + 처분 = 기말, 기말을 독립 재계산값과 대사.

    entries: 기준일 k 의 조정분개 목록. expected: {범주: 기말 부호 금액(독립 재계산)}
    """
    accts = (m.A['DTA'], m.A['DTL'])
    rows = []
    for cat, kinds in CATS.items():
        ln = [e for e in entries if e['acct'] in accts and e['kind'] in kinds]
        if cat == 'PPA':
            ln += [e for e in entries if e['acct'] in accts and e['kind'] == '처분' and e.get('dtcat') == 'PPA']
        elif cat == '외부차이':
            ln += [e for e in entries if e['acct'] in accts and e['kind'] == '처분' and e.get('dtcat') == '외부차이']
        opening = sum(e['amt'] for e in ln if e['sec'] == '개시')
        acq = sum(e['amt'] for e in ln if e['sec'] == '취득시점')
        pl = sum(e['amt'] for e in ln if e['sec'] == '당기' and e.get('dtside') == 'PL')
        oci = sum(e['amt'] for e in ln if e['sec'] == '당기' and e.get('dtside') == 'OCI')
        fx = sum(e['amt'] for e in ln if e['sec'] == '당기' and e.get('dtside') == 'FX')
        disp = sum(e['amt'] for e in ln if e['sec'] == '처분')
        close = opening + acq + pl + oci + fx + disp
        exp = expected.get(cat, 0)
        rows.append(dict(cat=cat, open=opening, acq=acq, pl=pl, oci=oci, fx=fx, disp=disp, close=close, expected=exp, diff=close - exp))
    return rows
