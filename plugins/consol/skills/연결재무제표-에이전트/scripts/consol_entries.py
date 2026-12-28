# -*- coding: utf-8 -*-
"""연결조정분개 생성 (종속회사 x 기준일 블록).

기준일마다 연결조정 전체를 새로 만든다. 구성은
  [종속회사별 블록] 취득시점(당기 취득) 또는 개시(전기 누적 이월), 당기, 처분 순서
  [연결실체 공통 블록] 회사 지정이 없는 수기조정
개시분개는 직전 회계연도말 조정분개를 그대로 이월하되 손익 계정은 이익잉여금으로 바꾸고, 채권채무·수익비용 상계는 이월하지 않는다.
직전 회계연도말이 이번 실행에 없으면 04_전기연결의 연결이월 JSON 을 쓰고, 그것도 없으면 취득일부터 재구성한다(가정, 재요청).

근거 (기준서 원문 확인분만)
  투자자본상계·영업권: K-IFRS 제1103호 문단 19, 32, 34 / 제1110호 문단 B86
  내부거래·미실현손익 제거: 제1110호 문단 B86
  비지배지분 귀속: 제1110호 문단 B94
  해외사업장 영업권·공정가치 조정액의 마감환율 환산: 제1021호 문단 47
"""
import copy
import datetime as dt

import consol_acq
import consol_assoc
import consol_eqm
import consol_ict
import consol_events
import consol_policy
import consol_pref
import consol_structure
from consol_common import (EQUITY, PL, r0, s_, months_between, amort_months, fy_label, fy_start, is_fy_end, TECH_DISPOSAL, IC_DIFF_BS, IC_DIFF_PL,
                           IC_FX_BS, IC_FX_PL)
from consol_model import tax_at
import consol_fx
from consol_fx import translate
from consol_tax import dt as dtax, outside_basis_target, ob_downstream

ONE = dt.timedelta(days=1)
IMP_KIND = '영업권손상'
OPEN_DIFF_COL = 21                  # 회사 시트 22번째 칸: 기초 이익잉여금 차이 처리(자본/당기손익)
OPEN_DIFF_KIND = '기초차이'
OPEN_DIFF_ACCT = '종속기업 전기 결산차이'
SEP_IMP_COL = 23                    # 회사 시트 24번째 칸: 지배기업 장부 종속기업투자 손상차손(환입) 계정
SEP_IMP_ACC_COL = 24                # 회사 시트 25번째 칸: 지배기업 장부 손상차손누계액 계정(공란 = 투자주식 계정에서 직접 차감)
SEP_IMP_KIND = '별도손상환원'


class Period:
    def __init__(self, m, k, st):
        self.m, self.k, self.st = m, k, st
        self.d = m.dates[k]
        self.F = m.fy_start[k]
        self.fy = fy_label(self.d, m.sm)
        self.E = []          # 조정분개 줄
        self.tr = {}         # 회사별 환산 결과
        self.led = {}        # 종속회사 보조원장 (영업권, FV차액, 외부차이 등)
        self.adj = {}        # 상향 미실현 당기 순이익 효과 (판매 종속회사별)
        self.up_bal = {}     # 상향 미실현 순액 잔액 (판매 종속회사별, 세후)
        self.un_inv = {}     # 기말 미실현 재고 (쌍별)
        self.un_ppe = {}     # 미실현 유형자산 누적 개월
        self.ic_exp_rev = []   # M20 채권채무 차이를 손익 계정으로 옮긴 몫(다음 연도 이월)
        self.un_ppe_x = {}   # M20 추가 조정(연결 잔여 내용연수·부대비용): 거래번호 -> 개월·금액
        self.un_tax = {}     # 기말 미실현 세효과 측정 세율 {'inv': {쌍: 세율}, 'ppe': {거래번호: 세율}} (다음 연도 기초 환원용)
        self.info = {}       # 종속회사별 계산 내역 (검증·렌더용)
        self.checks = []     # (항목, 값, 판정 기준) 엔진 내부 검토 항목

    def add(self, blk, sec, kind, memo, acct, amt, sub='', plug=False, cf=None, **kw):
        if not amt:
            return
        m = self.m
        if acct not in m.acc:
            m.errors.append(f'조정분개: 계정 {acct} 의 유형 미정')
        e = dict(k=self.k, blk=blk, sec=sec, kind=kind, memo=memo, acct=acct, amt=int(amt), sub=sub, plug=plug, cf=cf)
        e.update(kw)
        self.E.append(e)


def _tag(P, sec, s=None):
    m = P.m
    if sec == '취득시점':
        return f'취득시점 {m.co[s]["acq"].isoformat()}'
    if sec == '개시':
        return f'개시 {P.fy}'
    if sec == '처분':
        return f'처분 {m.co[s]["disp"].isoformat()}'
    return P.fy


def in_scope(m, s, k):
    c = m.co[s]
    d, F = m.dates[k], m.fy_start[k]
    if c['acq'] and c['acq'] > d:
        return False
    if c['disp'] and c['disp'] < F:
        return False
    return True


# ------------------------------------------------------------------ 보조원장 (종속회사별)
def new_ledger(m, s):
    L = dict(gw_fc=0.0, gw_book=0, bargain=0, fvd_book=[0] * len(m.ppa[s]), acc_book=[0] * len(m.ppa[s]),
             dtl_book=0, cum_m=[0] * len(m.ppa[s]), cum_fc=[0.0] * len(m.ppa[s]), ob_book=0, nci_book=0, acq_nci=0)
    if consol_policy.gw_amort_months(m.policy, s):
        # 영업권 상각(일반기업회계기준): 누적 상각 개월, 누적 상각액·손상액(기능통화). 상각하지 않는 실행에는 키를 두지 않는다
        L.update(gw_am_m=0, gw_am_fc=0.0, gw_imp_fc=0.0)
    if any(it.get('real') for it in m.ppa[s]):
        # PPA 실현 이벤트(03_PPA PPA실현 시트)가 있는 종속기업만: 항목별 실현 비율 누계(취득일 차액 대비)
        L['rl'] = [0.0] * len(m.ppa[s])
    return L


def acquisition(P, s, sec='취득시점'):
    """취득시점 투자자본상계 (금액은 취득일 환율)."""
    m = P.m
    c = m.co[s]
    L = P.led[s]
    ra = c['acq_rate']
    n = c.get('n_dir', c['nci'])       # 다단계: 직접 비지배율(소유관계 시트)
    tag = _tag(P, '취득시점', s)
    memo = f'{c["name"]} 취득({c["acq"].isoformat()}) 투자와 자본 상계'
    lines = []
    for a, v in m.acq_eq[s].items():
        lines.append((a, -r0(v * ra), '취득일 자본 제거'))
    na_fc = -sum(m.acq_eq[s].values())
    fvd_fc = 0.0
    dtl_fc = 0.0
    for i, it in enumerate(m.ppa[s]):
        x = r0(it['fvd'] * ra)
        lines.append((it['acct'], x, f'PPA {it["item"]} 공정가치 차액'))
        L['fvd_book'][i] = x
        _rf(P, s, i, 'acq', x)
        fvd_fc += it['fvd']
        dtl_fc += it['fvd'] * it['tax']
    dtl = -r0(dtl_fc * ra)
    L['dtl_book'] = dtl
    if dtl:
        lines.append((m.A['DTL'], dtl, 'PPA 차액 이연법인세부채'))
    fv_net_fc = na_fc + fvd_fc - dtl_fc
    if consol_pref.active(m, s) and (m.pref[s]['pref'] or m.pref[s]['others']):
        # 우선주·기타 자본요소(U19): 보통주 비지배 몫 + 우선주·기타 요소 측정액, 지배기업 우선주 투자 제거
        nci = consol_pref.acquisition_lines(P, s, lines, r0(fv_net_fc * ra), n)
    else:
        d0 = consol_acq.nci_extra(m, s) if consol_acq.active(m, s) else 0.0
        nci = -r0(n * fv_net_fc * ra + d0)
        lines.append((m.A['NCI'], nci, f'비지배지분 = 식별가능 순자산 공정가치 x {n:.4%}'
                      + (f' + 취득 전 결의 배당 지배 몫 {d0:,.0f}(지급 시 비지배지분 차감)' if d0 else '')))
    L['acq_nci'] = nci
    step = (getattr(m, 'steps', None) or {}).get(s)
    if consol_structure.acquisition_lines(P, s, lines):
        pass
    elif step:
        # 단계취득: 연결상 취득대가 = 이전 보유지분 취득일 공정가치 + 추가 대가 (제1103호 문단 32, 42). 장부와의 차이는 단계취득 분개
        lines.append((c['inv_acct'], -r0(step['fv'] + step['C']), '연결상 취득대가 = 이전 보유지분 공정가치 + 추가 대가 제거'))
    else:
        lines.append((c['inv_acct'], -r0(c['cons']), '지배기업 투자주식 제거'))
    for a, x, sub in lines:
        P.add(s, sec, '투자자본상계', memo, a, x, sub, tag=tag, dtside='ACQ')
    plug = -sum(x for _, x, _ in lines)
    if plug >= 0:
        P.add(s, sec, '투자자본상계', memo, m.A['GW'], plug, '영업권 = 대차 차액', plug=True, tag=tag)
        L['gw_fc'] = plug / ra
        L['gw_book'] = plug
        consol_structure.goodwill_split(P, s, r0(fv_net_fc * ra), plug)
    else:
        acct = m.A['BARGAIN'] if sec == '취득시점' else m.A['RE']
        m.ensure(m.A['BARGAIN'], '수익')       # 공시계정 = 계정명(염가매수차익 전용 줄)
        P.add(s, sec, '투자자본상계', memo, acct, plug, '염가매수차익 = 대차 차액', plug=True, tag=tag, cf='염가매수차익')
        L['bargain'] = -plug
    P.info[s]['acq'] = dict(na_fc=na_fc, fvd_fc=fvd_fc, dtl_fc=dtl_fc, fv_net_fc=fv_net_fc, nci=-nci, gw=plug, rate=ra)
    if founded(c):
        # 설립형 종속기업(회사 시트 비고 '설립'): 출자금과 설립 시 자본(지분 몫)을 상계. 영업권·공정가치 차액·염가매수차익이 생기지 않아야 한다
        if m.ppa[s]:
            P.checks.append((f'{s} 설립 출자로 표시된 회사에 공정가치 차액 행이 있습니다. 설립 출자가 맞는지, 차액 행을 둘지 알려 주시겠어요?',
                             len(m.ppa[s]), 'REVIEW'))
        if abs(plug) > max(m.tol, 1):
            P.checks.append((f'{s} 설립 출자인데 출자금과 설립 시 자본 지분 몫이 {plug:,.0f}원 다릅니다. '
                             f'{"영업권" if plug > 0 else "염가매수차익"}으로 계산해 두었습니다. 차이 원인(납입 환율, 주주별 납입 비율 등)을 알려 주시겠어요?',
                             plug, 'REVIEW'))
    if consol_acq.active(m, s):
        consol_acq.acq_cost_lines(P, s, sec, tag if sec == '취득시점' else _tag(P, '개시'))
    if step:
        consol_events.step_acquisition(P, s, sec, _tag(P, '개시'), tag)


def _dtl_target(m, s, L, rate):
    """PPA 이연법인세부채 잔액(부호 금액, 대변 -) = 항목별 잔여 차액(기능통화) x 세율 합계를 환율로 바꿔 한 번 반올림.

    국내 종속기업은 기간 세효과를 이 잔액의 기말 - 기초로 잡는다. 기간마다 세효과를 반올림해 누적하면 잔액 x 세율과
    끝전(1~2원)이 벌어지므로 잔액에서 거꾸로 낸다(K-IFRS 제1012호 문단 47, 이연법인세는 일시적차이 x 세율)."""
    rl = L.get('rl') or [0.0] * len(m.ppa[s])
    tx = ppa_rates(m, s, L)
    return -r0(sum((it['fvd'] * (1 - rl[i]) - L['cum_fc'][i]) * tx[i] for i, it in enumerate(m.ppa[s])) * rate)


def ppa_rates(m, s, L):
    """PPA 항목별 이연법인세 현재 세율. 기간별세율 시트로 바뀐 적이 있으면 보조원장 ptx, 아니면 취득일 세율(PPA 시트)."""
    return L.get('ptx') or [it['tax'] for it in m.ppa[s]]


def ppa_tax_change(P, s, k, sec='당기', ra=None):
    """기간별세율 시트로 PPA 이연법인세 세율이 바뀐 기간: 기말 잔여 차액 x (새 세율 - 종전 세율) 을 법인세비용으로(K-IFRS 제1012호 문단 60,
    일반기업회계기준 제22장 문단 22.47). 영업권은 취득일 세율로 잰 금액을 바꾸지 않는다. 반환: 세효과(이연법인세부채 감소 +)."""
    m = P.m
    r = tax_at(m, s, k, 'ppa')
    if r is None or not m.ppa[s]:
        return 0
    L = P.led[s]
    old = ppa_rates(m, s, L)
    if all(abs(x - r) < 1e-12 for x in old):
        return 0
    c = m.co[s]
    rl = L.get('rl') or [0.0] * len(m.ppa[s])
    if c['foreign']:
        ra = ra if ra is not None else P.tr[s]['ra']
        t = -r0(sum((it['fvd'] * (1 - rl[i]) - L['cum_fc'][i]) * (r - old[i]) for i, it in enumerate(m.ppa[s])) * ra)
        L['ptx'] = [r] * len(old)
    else:
        L['ptx'] = [r] * len(old)
        t = _dtl_target(m, s, L, c['acq_rate']) - L['dtl_book']
    if t:
        memo = f'{c["name"]} PPA 이연법인세 세율 변동 재측정'
        tag = _tag(P, sec, s)
        P.add(s, sec, 'PPA상각', memo, m.A['DTL'], t, f'잔여 공정가치 차액 x (새 세율 {r:.2%} - 종전 세율)', tag=tag, dtside='PL')
        P.add(s, sec, 'PPA상각', memo, m.A['TAX'], -t, '', tag=tag, cf=m.A['TAX'])
        L['dtl_book'] += t
    return t


def ppa_amort(P, s, end, sec='당기', ra=None, label=None):
    m = P.m
    c = m.co[s]
    L = P.led[s]
    start = max(P.F, c['acq'])
    ra = ra if ra is not None else P.tr[s]['ra']
    tot, tax_tot = 0, 0
    for i, it in enumerate(m.ppa[s]):
        if not it['amort'] or it['life'] <= 0:
            continue
        mon = amort_months(start, end, m.half, m.am_unit)
        mon = max(0, min(mon, it['life'] - L['cum_m'][i]))
        if mon == 0:
            continue
        a_fc = it['fvd'] * mon / it['life']
        x = r0(a_fc * ra)
        L['cum_m'][i] += mon
        L['cum_fc'][i] += a_fc
        if c['foreign']:
            t = r0(a_fc * ppa_rates(m, s, L)[i] * ra)      # 평균환율 손익 효과, 기말 잔액과의 끝전은 fx_gw_fvd 가 환산으로 맞춘다
        else:
            t = _dtl_target(m, s, L, c['acq_rate']) - L['dtl_book']
        memo = label or f'{c["name"]} PPA {it["item"]} 상각 {mon}개월'
        P.add(s, sec, 'PPA상각', memo, it['exp'], x, f'{it["fvd"]:,.0f} / {it["life"]}개월 x {mon}', tag=_tag(P, sec, s), cf=it['exp'])
        P.add(s, sec, 'PPA상각', memo, it['accum'], -x, '', tag=_tag(P, sec, s))
        if t:
            P.add(s, sec, 'PPA상각', memo, m.A['DTL'], t, f'세율 {ppa_rates(m, s, L)[i]:.2%}', tag=_tag(P, sec, s), dtside='PL')
            P.add(s, sec, 'PPA상각', memo, m.A['TAX'], -t, '', tag=_tag(P, sec, s), cf=m.A['TAX'])
        L['acc_book'][i] -= x
        L['dtl_book'] += t
        tot += x
        tax_tot += t
        _rf(P, s, i, 'amort', x)
    x, t = ppa_realize(P, s, start, end, sec, ra)
    return tot + x, tax_tot + t


def ppa_realize(P, s, start, end, sec, ra):
    """비상각 PPA 항목의 외부 처분·판매 실현(U10, 03_PPA PPA실현 시트). 실현일이 start~end 인 이벤트만.

    실현액 = 취득일 공정가치 차액 x 실현 비율. 종속기업 처분손익(또는 매출원가)을 연결 장부금액 기준으로 조정하고
    이연법인세부채도 같은 비율로 소멸한다(K-IFRS 제1110호 문단 B88, 일반기업회계기준 제4장 문단 실4.19, K-IFRS 제1012호 문단 16).
    세후 금액은 ppa_amort 합계로 돌려 비지배 몫 배분(nci_current)에 들어간다. 해외는 평균환율, 국내는 누계 반올림 차액."""
    m = P.m
    c = m.co[s]
    L = P.led[s]
    if 'rl' not in L:
        if not any(it.get('real') for it in m.ppa[s]):
            return 0, 0
        L['rl'] = [0.0] * len(m.ppa[s])      # 구 이월 장부(실현 누계 없음)
    tot, tax_tot = 0, 0
    tag = _tag(P, sec, s)
    for i, it in enumerate(m.ppa[s]):
        for ev in it.get('real') or []:
            d = ev['date']
            if not (start <= d <= end):
                continue
            q0, q = L['rl'][i], ev['ratio']
            if c['foreign']:
                x = r0(it['fvd'] * q * ra)
                t = r0(it['fvd'] * ppa_rates(m, s, L)[i] * q * ra)
            else:
                r = c['acq_rate']
                x = r0(it['fvd'] * (q0 + q) * r) - r0(it['fvd'] * q0 * r)
                L['rl'][i] = q0 + q
                t = _dtl_target(m, s, L, r) - L['dtl_book']
            memo = f'{c["name"]} PPA {it["item"]} 공정가치 차액 실현 {q:.2%}({d.isoformat()})'
            P.add(s, sec, 'PPA상각', memo, ev['acct'], x, f'{it["fvd"]:,.0f} x {q:.4f}', tag=tag, cf=ev['acct'], ppa_real=it['item'])
            P.add(s, sec, 'PPA상각', memo, it['acct'], -x, '', tag=tag, ppa_real=it['item'])
            if t:
                P.add(s, sec, 'PPA상각', memo, m.A['DTL'], t, f'세율 {ppa_rates(m, s, L)[i]:.2%}', tag=tag, dtside='PL', ppa_real=it['item'])
                P.add(s, sec, 'PPA상각', memo, m.A['TAX'], -t, '', tag=tag, cf=m.A['TAX'], ppa_real=it['item'])
            L['rl'][i] = q0 + q
            L['fvd_book'][i] -= x
            L['dtl_book'] += t
            tot += x
            tax_tot += t
            _rf(P, s, i, 'real', x)
    return tot, tax_tot


def _rf(P, s, i, key, v):
    """PPA 차액 항목별 롤포워드 원천(V21). 실현 이벤트가 있는 종속기업만 모은다."""
    f = getattr(P, 'ppa_rf', None)
    if f is None or s not in f:
        return
    f[s][i][key] += v


def ppa_rf_begin(P, s):
    m = P.m
    L = P.led[s]
    if 'rl' not in L and not any(it.get('real') for it in m.ppa[s]):
        return
    if not hasattr(P, 'ppa_rf'):
        P.ppa_rf = {}
    P.ppa_rf[s] = [dict(open=L['fvd_book'][i] + L['acc_book'][i], acq=0, amort=0, real=0, fx=0) for i in range(len(m.ppa[s]))]


def ppa_rf_end(P, s, end):
    """V21 원천: 항목별 기초 + 취득 - 상각 - 실현 ± 환산 = 기말과 독립 재계산용 입력(실현 비율 입력 누계)."""
    f = getattr(P, 'ppa_rf', None)
    if not f or s not in f:
        return
    m = P.m
    L = P.led[s]
    out = []
    for i, it in enumerate(m.ppa[s]):
        x = f[s][i]
        q_in = sum(ev['ratio'] for ev in it.get('real') or [] if ev['date'] <= end)
        out.append(dict(item=it['item'], fvd=it['fvd'], amort_on=bool(it['amort']), life=it['life'], open=x['open'], acq=x['acq'],
                        amort=x['amort'], real=x['real'], fx=x['fx'], close=L['fvd_book'][i] + L['acc_book'][i],
                        rl=L.get('rl', [0.0] * len(m.ppa[s]))[i], q_in=q_in, end=end.isoformat(), half=m.half,
                        **({'unit': m.am_unit} if m.am_unit != '월' else {})))
    P.info[s]['ppa_rf'] = out


def gw_amort(P, s, end, sec='당기', ra=None, fold=False, start=None):
    """영업권 정액 상각(일반기업회계기준 제12장 문단 12.32). 정책이 상각하지 않거나 내용연수 미입력이면 0.

    기간: 월할은 취득일부터, 연할은 취득 회계연도 시작일부터 월 단위(월할 기준일 설정). 손상 후에는 잔액을 남은 개월로 나눈다.
    해외 영업권은 기능통화로 상각해 평균환율로 환산하고, 잔액은 fx_gw_fvd 가 마감환율로 다시 환산한다. 전액 지배기업 귀속.
    fold=True 는 구 이월 JSON(상각 누계 없음) 따라잡기: 취득일부터 end 까지, 상각비 대신 이익잉여금.
    start 는 지분변동 이벤트로 상각 기간을 나눌 때 뒤 구간 시작일(consol_events.gw_amort_split)."""
    m = P.m
    c = m.co[s]
    L = P.led[s]
    life = consol_policy.gw_amort_months(m.policy, s)
    if not life or 'gw_am_m' not in L or L['gw_fc'] <= 0 or not L['gw_book']:
        return 0
    yearly = consol_policy.gw_proration(m.policy) == '연할'
    if start is not None:
        pass
    elif P.F > c['acq'] and not fold:
        start = P.F
    else:
        start = fy_start(c['acq'], m.sm) if yearly else c['acq']
    rem = life - L['gw_am_m']
    mon = min(amort_months(start, end, m.half, m.am_unit), rem)
    if mon <= 0:
        return 0
    base = L['gw_fc'] - L['gw_am_fc'] - L['gw_imp_fc']
    a_fc = base * mon / rem
    ra = ra if ra is not None else P.tr[s]['ra']
    if c['foreign']:
        x = r0(a_fc * ra)
    else:
        x = r0(L['gw_am_fc'] + a_fc) - r0(L['gw_am_fc'])
    acct = m.A['RE'] if fold else consol_policy.GW_AMORT_ACCT
    if not fold:
        m.ensure(acct, '비용', acct)
    tag = _tag(P, sec, s)
    memo = f'{c["name"]} 영업권 상각 {mon}개월' + (' (전기 누적 따라잡기)' if fold else '')
    P.add(s, sec, '영업권상각', memo, acct, x, f'{base:,.0f} / 잔여 {rem}개월 x {mon}', tag=tag, cf=None if fold else acct)
    P.add(s, sec, '영업권상각', memo, m.A['GW'], -x, '지배기업 귀속(비지배 영업권이 있으면 그 몫은 비지배지분)', tag=tag)
    L['gw_am_m'] += mon
    L['gw_am_fc'] += a_fc
    L['gw_book'] -= x
    g = L.get('gw_nci', 0.0)
    if g > 0 and x and not fold:
        # 비지배 영업권(일부처분 nci_transfer)이 있으면 상각비 중 그 비율은 비지배지분 귀속(제4장 적용사례6)
        y = r0(g * x)
        if y:
            memo2 = f'{c["name"]} 영업권 상각 중 비지배 몫 {g:.2%}'
            P.add(s, sec, '비지배지분', memo2, m.A['RE'], -y, f'상각 {x:,.0f} x 비지배 영업권 비율', tag=tag)
            P.add(s, sec, '비지배지분', memo2, m.A['NCI'], y, '', tag=tag, nci='NI')
            P.info.setdefault(s, {})['gw_nci_amort'] = P.info.get(s, {}).get('gw_nci_amort', 0) + y
    return x


def gw_impairment_manual(P, s, e):
    """상각 중인 영업권에 대한 수기조정: 대변은 손상(이후 상각 기준액 감소), 차변은 환입이라 입력 결함(일반기업회계기준 제20장 문단 20.28)."""
    m = P.m
    L = P.led.get(s)
    if e['acct'] != m.A['GW'] or not L or 'gw_am_m' not in L or not e['amt']:
        return
    if e['amt'] > 0:
        m.errors.append(f'수기조정: {s} 영업권 차변 {e["amt"]:,.0f} 은 손상차손 환입. 영업권 손상차손은 환입하지 않음')
        return
    rc = P.tr[s]['rc'] if m.co[s]['foreign'] else 1.0
    L['gw_imp_fc'] += -r0(e['amt']) / rc
    L['gw_book'] += r0(e['amt'])


def gw_impairment(P, s, sec='당기'):
    """영업권 손상차손 입력(U11, 03_PPA 영업권손상 시트). 손상검사 계산은 범위 밖이고 입력 금액(기능통화, 회계연도 누계)만 반영한다.

    차) 영업권손상차손 / 대) 영업권. 비례지분 측정 영업권은 지배기업 몫뿐이라 손상차손은 지배 귀속이다(비지배 영업권이 있으면 그 비율은
    비지배지분). 환입은 입력 단계에서 거부(K-IFRS 제1036호 문단 124, 일반기업회계기준 제20장 문단 20.28). 상각하는 영업권은 이후 남은
    개월로 상각한다. 해외 영업권은 기능통화 손상액을 평균환율로 환산하고 잔액은 마감환율로 다시 환산(fx_gw_fvd)."""
    m = P.m
    x_in = (getattr(m, 'gw_imp', None) or {}).get((s, P.k))
    if not x_in:
        return 0
    c = m.co[s]
    L = P.led[s]
    rem = L['gw_fc'] - L.get('gw_am_fc', 0) - L.get('gw_imp_fc', 0)
    v = x_in['amt']
    if L['gw_book'] <= 0 or rem <= 0:
        m.errors.append(f'영업권손상: {s} 기준일{P.k + 1} 손상차손 {v:,.0f} 입력, 영업권 잔액 없음')
        return 0
    if v > rem + 0.5:
        m.errors.append(f'영업권손상: {s} 기준일{P.k + 1} 손상차손 {v:,.0f} 이 영업권 잔액(기능통화) {rem:,.0f} 초과')
        return 0
    if c['foreign']:
        x = r0(v * P.tr[s]['ra'])
    else:
        x = min(r0(v), L['gw_book'])
    acct = x_in['acct']
    tag = _tag(P, sec, s)
    memo = f'{c["name"]} 영업권 손상차손(입력값)'
    P.add(s, sec, IMP_KIND, memo, acct, x, f'기능통화 {v:,.0f}', tag=tag, cf=acct)
    P.add(s, sec, IMP_KIND, memo, m.A['GW'], -x, '지배기업 귀속(비지배 영업권이 있으면 그 몫은 비지배지분)', tag=tag)
    L['gw_imp_fc'] = L.get('gw_imp_fc', 0.0) + v
    L['gw_book'] -= x
    g = L.get('gw_nci', 0.0)
    if g > 0 and x:
        y = r0(g * x)
        if y:
            memo2 = f'{c["name"]} 영업권 손상차손 중 비지배 몫 {g:.2%}'
            P.add(s, sec, '비지배지분', memo2, m.A['RE'], -y, f'손상 {x:,.0f} x 비지배 영업권 비율', tag=tag)
            P.add(s, sec, '비지배지분', memo2, m.A['NCI'], y, '', tag=tag, nci='NI')
            P.info.setdefault(s, {})['gw_nci_amort'] = P.info.get(s, {}).get('gw_nci_amort', 0) + y
    P.info[s]['gw_imp_in'] = v
    return x


def gw_impairment_open(P, sub, s, ro):
    """첫 기간 전 영업권 손상 누계(영업권손상 시트 기준일 번호 0): 재구성 개시분개. 차) 이익잉여금 / 대) 영업권."""
    m = P.m
    c = m.co[s]
    L = sub.led[s]
    v = (getattr(m, 'gw_imp0', None) or {}).get(s)
    rem = L['gw_fc'] - L.get('gw_am_fc', 0) - L.get('gw_imp_fc', 0)
    if v is None:
        if L['gw_book'] > 0 and not consol_policy.gw_amort_months(m.policy, s):
            P.checks.append((f'{s} 영업권 {L["gw_book"]:,.0f}: 전기 이월 자료 없이 취득일부터 다시 계산했고 첫 기간 전 손상차손은 없는 것으로 두었습니다. '
                             '전기까지 인식한 손상이 있으면 영업권손상 시트에 기준일 번호 0 으로 누계를 넣어 주십시오(없으면 금액 0)', L['gw_book'], 'REVIEW'))
        return
    if not v:
        return
    if v > rem + 0.5:
        m.errors.append(f'영업권손상: {s} 첫 기간 전 손상 누계 {v:,.0f} 이 영업권 잔액(기능통화) {rem:,.0f} 초과')
        return
    x = min(r0(v * ro), L['gw_book'])
    memo = f'{c["name"]} 영업권 손상차손 첫 기간 전 누계(입력값)'
    sub.add(s, '개시', IMP_KIND, memo, m.A['RE'], x, f'기능통화 {v:,.0f}', tag=_tag(P, '개시'))
    sub.add(s, '개시', IMP_KIND, memo, m.A['GW'], -x, '', tag=_tag(P, '개시'))
    L['gw_imp_fc'] = L.get('gw_imp_fc', 0.0) + v
    L['gw_book'] -= x


def _co_cell(m, s, col):
    for r in (getattr(m, 'raw', None) or {}).get('회사', []):
        if s_(r[0]) == s:
            return s_(r[col]) if len(r) > col else ''
    return ''


def sep_impairment_review(P, s):
    """손상차손 칸이 공란일 때 지배기업 장부 투자주식이 취득대가(당기 지분변동 반영 후)보다 작으면 REVIEW.
    consol_events.post 뒤에 불러야 당기 일부처분·추가취득의 투자주식 변동(ev_inv)이 들어간다."""
    m = P.m
    c = m.co[s]
    k = P.k
    if _co_cell(m, s, SEP_IMP_COL) or _co_cell(m, s, SEP_IMP_ACC_COL):
        return
    inv = c['inv_acct']
    shared_inv = any(x != s and m.co[x].get('inv_acct') == inv for x in m.subs)
    eqm = (getattr(m, 'eqm_basis', None) or {}).get(s) == consol_policy.BASIS_EQUITY
    book = m.bal[m.parent][k].get(inv, 0)
    cost = c['cons'] + P.led[s].get('ev_inv', 0)
    if not shared_inv and not eqm and c['acq'] < P.d and not m.disposed_at.get((s, k)) and book < cost - max(m.tol, 1):
        P.checks.append((f'{s} 지배기업 장부 투자주식({inv}) {book:,.0f} 이 취득대가 {cost:,.0f} 보다 작습니다. 별도재무제표 손상이면 회사 시트 '
                         '24번째 칸에 손상차손 계정(25번째 칸은 손상차손누계액 계정, 직접 차감이면 공란)을 넣어 주시면 연결에서 되돌립니다', cost - book, 'REVIEW'))


def sep_impairment(P, s, sec='당기'):
    """지배기업 별도재무제표의 종속기업투자 손상차손(환입) 되돌림. 연결에서는 투자주식을 취득대가로 전액 상계하므로
    별도 장부의 손상차손과 투자주식(또는 손상차손누계액) 감소는 연결 실체 밖에서 생긴 금액이 아니다(K-IFRS 제1110호 문단 B86 (2) 상계, 유추).

    입력: 회사 시트 24번째 칸 = 지배기업 장부 손상차손(환입) 손익 계정(그 종속기업 전용), 25번째 칸 = 손상차손누계액 계정(공란 = 투자주식 계정).
    금액: 지배기업 잔액의 그 손익 계정 기준일 금액(차변 + 손상, 대변 - 환입, 회계연도 누계).
    분개(블록 = 종속기업): 차) 손상차손누계액(또는 투자주식) I / 대) 손상차손 계정 I (CF 는 같은 손익조정 줄에서 되돌림).
    다음 연도는 개시분개(손익은 이익잉여금)로 자동 이월. 칸 공란이면 종전 그대로이고, 지배기업 투자주식이 취득대가보다 작으면 REVIEW.
    이월 자료가 없어 재구성하는 기간은 기초 누계 = 기준일 누계 감소액 - 당기 금액을 개시분개로 넣고 가정 행."""
    m = P.m
    c = m.co[s]
    k = P.k
    pb = m.bal[m.parent][k]
    acct = _co_cell(m, s, SEP_IMP_COL)
    contra = _co_cell(m, s, SEP_IMP_ACC_COL)
    inv = c['inv_acct']
    shared_inv = any(x != s and m.co[x].get('inv_acct') == inv for x in m.subs)
    eqm = (getattr(m, 'eqm_basis', None) or {}).get(s) == consol_policy.BASIS_EQUITY
    if not acct:
        if contra:
            m.errors.append(f'회사 {s}: 손상차손누계액 계정만 있고 손상차손 계정(24번째 칸)이 비어 있습니다. 손상차손 계정을 함께 넣어 주세요')
            return 0
        # 장부 투자주식과 취득대가 비교는 당기 지분변동(ev_inv) 반영 뒤 sep_impairment_review 에서 한다
        return 0
    if eqm:
        m.errors.append(f'회사 {s}: 지분법 장부 종속기업의 별도 손상 되돌림은 아직 자동 처리하지 않습니다. 수기조정으로 넣어 주시면 반영됩니다')
        return 0
    if acct not in m.acc or m.acc[acct]['type'] not in PL:
        m.errors.append(f'회사 {s}: 손상차손 계정 "{acct}" 이 지배기업 손익 계정이 아닙니다(잔액 시트 계정과목과 계정유형 확인)')
        return 0
    if contra and (contra not in m.acc or m.acc[contra]['type'] != '자산'):
        m.errors.append(f'회사 {s}: 손상차손누계액 계정 "{contra}" 이 지배기업 자산(차감) 계정이 아닙니다')
        return 0
    others = [x for x in m.subs if x != s and _co_cell(m, x, SEP_IMP_COL) == acct]
    if others:
        m.errors.append(f'회사 {s}: 손상차손 계정 "{acct}" 을 {", ".join(others)} 도 지정했습니다. 종속기업마다 전용 계정이 필요합니다'
                        '(나눌 수 없으면 수기조정으로 넣어 주시면 반영됩니다)')
        return 0
    tgt = contra or inv
    I = r0(pb.get(acct, 0))
    L = P.led[s]
    memo = f'{c["name"]} 지배기업 별도재무제표 종속기업투자 손상' + ('환입' if I < 0 else '차손') + ' 되돌림'
    x0 = 0
    if P.info[s]['open'].get('src') == '재구성':
        cum = -r0(pb.get(contra, 0)) if contra else (None if shared_inv else r0(c['cons'] - pb.get(inv, 0)))
        if cum is None:
            P.checks.append((f'{s} 별도 손상 기초 누계: 이월 자료가 없고 투자주식 계정을 다른 종속기업과 함께 써서 알 수 없음. '
                             '기초 누계는 수기조정으로 넣어 주시면 반영됩니다', 0, 'REVIEW'))
        else:
            x0 = cum - I
            if x0:
                P.add(s, '개시', SEP_IMP_KIND, '개시(재구성): ' + memo, tgt, x0, '기초 손상 누계(기준일 누계 - 당기)', tag=_tag(P, '개시'))
                P.add(s, '개시', SEP_IMP_KIND, '개시(재구성): ' + memo, m.A['RE'], -x0, '', tag=_tag(P, '개시'))
                m.assumptions.append(('별도 손상', s, f'이월 자료 없음, 기초 손상 누계 {x0:,.0f} 을 기준일 장부에서 역산', x0))
    if I:
        P.add(s, sec, SEP_IMP_KIND, memo, tgt, I, f'지배기업 {acct} {I:,.0f}', tag=_tag(P, sec, s))
        P.add(s, sec, SEP_IMP_KIND, memo, acct, -I, '', tag=_tag(P, sec, s), cf=acct)
    L['sep_imp'] = L.get('sep_imp', 0) + x0 + I
    if L['sep_imp'] < -max(m.tol, 1):
        m.errors.append(f'회사 {s} 기준일{k + 1}: 별도 손상 환입 누계가 손상차손 누계를 넘습니다({L["sep_imp"]:,.0f}). 손상차손 계정 금액을 확인해 주세요')
    if I or x0:
        P.info[s]['sep_imp'] = dict(cur=I, open=x0, cum=L['sep_imp'], acct=acct, contra=contra)
    return I


def gw_summary(P, s):
    """영업권 롤포워드 원천(V17): 블록 s 의 영업권 줄을 구간·종류로 나눈다."""
    m = P.m
    L = P.led[s]
    life = consol_policy.gw_amort_months(m.policy, s)
    impaired = L.get('gw_imp_fc', 0) > 0 and 'gw_am_m' not in L      # 상각하지 않는 영업권(K-IFRS)의 손상 입력(U11)
    if not impaired and (not life or 'gw_am_m' not in L):
        return
    if impaired:
        life = None
    g = [e for e in P.E if e['blk'] == s and e['acct'] == m.A['GW']]
    sm = lambda f: sum(e['amt'] for e in g if f(e))
    P.info[s]['gw'] = dict(
        life_m=life, basis=consol_policy.gw_proration(m.policy), half=m.half, sm=m.sm, gw_fc=L['gw_fc'], cum_m=L.get('gw_am_m', 0),
        imp_fc=L['gw_imp_fc'], **({'unit': m.am_unit} if m.am_unit != '월' else {}),
        **({'imp_in': P.info[s].get('gw_imp_in', 0), 'imp_open_fc': L['gw_imp_fc'] - P.info[s].get('gw_imp_in', 0)} if impaired else {}),
        open=sm(lambda e: e['sec'] == '개시'), acq=sm(lambda e: e['sec'] == '취득시점'),
        amort=-sm(lambda e: e['sec'] == '당기' and e['kind'] == '영업권상각'),
        imp=-sm(lambda e: e['sec'] == '당기' and e['kind'] in ('수기조정', IMP_KIND)),
        fx=sm(lambda e: e['sec'] == '당기' and e['kind'] == '환산'),
        disp=-sm(lambda e: e['sec'] == '처분'), close=sm(lambda e: True))
    ev = -sm(lambda e: e['sec'] == '당기' and e['kind'] == consol_events.KIND)
    if ev:
        P.info[s]['gw']['eqtx'] = ev


def fx_gw_fvd(P, s, rc, sec='당기'):
    """영업권·FV차액(상각누계·이연법인세 포함) 을 마감환율로 다시 환산 (제1021호 문단 47)."""
    m = P.m
    c = m.co[s]
    if not c['foreign']:
        return 0, 0
    L = P.led[s]
    p, n = c['share'], c['nci']
    tag = _tag(P, sec, s)
    memo = f'{c["name"]} 영업권·공정가치 차액 마감환율 환산'
    d_gw = r0((L['gw_fc'] - L.get('gw_am_fc', 0) - L.get('gw_imp_fc', 0)) * rc) - L['gw_book'] if L['gw_book'] else 0
    g = L.get('gw_nci', 0.0) if L.get('gw_mt') else 0.0
    if d_gw and g:
        # 다단계: 보유회사 비지배를 통한 영업권 간접 몫(γ)은 비지배지분
        y = r0(g * d_gw)
        P.add(s, sec, '환산', memo, m.A['GW'], d_gw, f'영업권 환산차이(보유회사 비지배 간접 몫 {g:.2%})', tag=tag)
        P.add(s, sec, '환산', memo, m.A['CTA'], -(d_gw - y), '', tag=tag, oci='GW')
        if y:
            P.add(s, sec, '환산', memo, m.A['NCI'], -y, '영업권 환산차이 중 보유회사 비지배 간접 몫', tag=tag, nci='OCI')
        L['gw_book'] += d_gw
        d_gw -= y
    elif d_gw:
        P.add(s, sec, '환산', memo, m.A['GW'], d_gw, '영업권(부분영업권) 환산차이 전액 지배', tag=tag)
        P.add(s, sec, '환산', memo, m.A['CTA'], -d_gw, '', tag=tag, oci='GW')
        L['gw_book'] += d_gw
    net = 0
    dtl_fc = 0.0
    rl = L.get('rl') or [0.0] * len(m.ppa[s])     # 실현 비율 누계(U10). 없으면 0
    tx = ppa_rates(m, s, L)
    for i, it in enumerate(m.ppa[s]):
        t1 = r0(it['fvd'] * (1 - rl[i]) * rc) - L['fvd_book'][i]
        t2 = -r0(L['cum_fc'][i] * rc) - L['acc_book'][i]
        P.add(s, sec, '환산', memo, it['acct'], t1, f'PPA {it["item"]}', tag=tag)
        if it['amort']:
            P.add(s, sec, '환산', memo, it['accum'], t2, f'PPA {it["item"]} 상각누계', tag=tag)
        else:
            t2 = 0
        L['fvd_book'][i] += t1
        L['acc_book'][i] += t2
        _rf(P, s, i, 'fx', t1 + t2)
        net += t1 + t2
        dtl_fc += (it['fvd'] * (1 - rl[i]) - L['cum_fc'][i]) * tx[i]
    t3 = -r0(dtl_fc * rc) - L['dtl_book']
    P.add(s, sec, '환산', memo, m.A['DTL'], t3, 'PPA 이연법인세부채', tag=tag, dtside='FX')
    L['dtl_book'] += t3
    net += t3
    pp = r0(p * net)
    P.add(s, sec, '환산', memo, m.A['CTA'], -pp, f'FV차액 환산차이 지배 {p:.2%}', tag=tag, oci='FVD')
    P.add(s, sec, '환산', memo, m.A['NCI'], -(net - pp), f'FV차액 환산차이 비지배 {n:.2%}', tag=tag, nci='OCI')
    return d_gw, pp


def dividends(P, s, sec='당기'):
    m = P.m
    c = m.co[s]
    x = consol_structure.dividends(P, s, sec, _tag(P, sec, s), f'{c["name"]} 배당 중 연결실체 수취분 제거, 비지배 몫은 비지배지분 차감')
    if x is not None:
        return x
    allrows = [d for d in m.div[P.k] if d['payer'] == s]
    if not allrows:
        return 0, 0
    rows = [d for d in allrows if not d.get('cls')]
    xD, xDp = _class_dividends(P, s, [d for d in allrows if d.get('cls')], sec)
    if not rows:
        return xD, xDp
    D = sum(d['total'] for d in rows)
    Dp = sum(d['parent'] for d in rows)
    acct = next((d['acct'] for d in rows if d['acct']), '')
    if not acct:
        m.errors.append(f'배당: {s} 배당금수익 계정 공란')
        return D, Dp
    tag = _tag(P, sec, s)
    memo = f'{c["name"]} 배당 중 지배기업 수취분 제거, 비지배 몫은 비지배지분 차감'
    P.add(s, sec, '배당', memo, acct, r0(Dp), '지배기업 배당금수익 제거', tag=tag, cf=m.cfname.get('배당금수익 조정'))
    # 불균등배당(KC-NCI-007): 비지배지분은 지분율 몫 n x D 만 줄이고, 비지배주주 수취액과의 차이(주주 간 부의 이전)
    # wt = (D - Dp) - n x D 는 지배기업 소유주 자본(정책 자본거래 계정)으로. 차이가 허용오차 이내면 종전대로 수취액 전액
    ev_cur = [e for e in (getattr(m, 'events', None) or {}).get(s, []) if P.F <= e['date'] <= P.d and e['type'] != 'NOOP']
    if ev_cur and any(d.get('date') for d in rows):
        # 지분변동 이벤트 연도: 배당일의 지분율로 비지배 몫(이벤트 전 배당은 이벤트 전 지분율)
        n_rows = [(1 - consol_events.share_at(m, s, d['date'], c['share']) if d.get('date') else c['nci'], d['total']) for d in rows]
        nd = sum(r0(n_ * t_) for n_, t_ in n_rows)
        p_exp = D - sum(n_ * t_ for n_, t_ in n_rows)
    else:
        nd = r0(c['nci'] * D)
        p_exp = c['share'] * D
        if ev_cur and D:
            P.checks.append((f'{s} 배당 {D:,.0f}: 지분변동 이벤트 연도인데 배당일 칸 공란. 이벤트 뒤 배당으로 보고 기말 지분율 {c["share"]:.2%} 로 비지배 몫 계산'
                             '(이벤트 전 배당이면 02 배당 시트 배당일 입력)', D, 'INFO'))
    wt = r0(D - Dp) - nd
    if abs(wt) <= max(m.tol, 1):
        nd, wt = r0(D - Dp), 0
    P.add(s, sec, '배당', memo, m.A['NCI'], nd, '비지배주주 배당' + (f' 중 지분율 {c["nci"]:.2%} 몫' if wt else ''), tag=tag, nci='DIV')
    if wt:
        names = consol_policy.eqtx_accounts(m.policy)
        a, disc = names[0] if (len(names) == 1 or wt < 0) else names[-1]
        m.ensure(a, '자본-기타', disc)
        P.add(s, sec, '배당', memo, a, wt, '불균등배당 부의 이전(지배 귀속 자본)', tag=tag, eqtx='DIV')
    P.add(s, sec, '배당', memo, m.A['RE'], -r0(D), '종속기업 이익잉여금 감소 환원', tag=tag)
    if wt:
        P.checks.append((f'{s} 불균등배당: 지배기업 수취액과 지분율 x 지급총액 차이. 비지배지분은 지분율 몫만 차감하고 차이 {wt:,.0f} 은 '
                         f'지배기업 소유주 자본({a})으로 처리(기준서 명문 없음, 자본거래 유추). 배당 결의상 주주별 배당률 확인',
                         Dp - p_exp, 'REVIEW'))
    return D + xD, Dp + xDp


def _class_dividends(P, s, rows, sec):
    """배당 구분이 있는 행: 우선주 배당(우선주 비지배 비율 몫, 우선주 몫 Q 차감)과 취득 전 결의 배당(지배기업 수취 없음, 비지배지분 차감)."""
    m = P.m
    c = m.co[s]
    if not rows:
        return 0, 0
    tag = _tag(P, sec, s)
    D = Dp = 0
    for cls in ('우선주', '취득전'):
        rr = [d for d in rows if d['cls'] == cls]
        if not rr:
            continue
        d_t = sum(d['total'] for d in rr)
        d_p = sum(d['parent'] for d in rr)
        acct = next((d['acct'] for d in rr if d['acct']), '')
        memo = f'{c["name"]} {cls} 배당 중 지배기업 수취분 제거, 비지배 몫은 비지배지분 차감'
        if d_p:
            if not acct:
                m.errors.append(f'배당: {s} {cls} 배당 배당금수익 계정 공란')
                continue
            P.add(s, sec, '배당', memo, acct, r0(d_p), '지배기업 배당금수익 제거', tag=tag, cf=m.cfname.get('배당금수익 조정'))
        P.add(s, sec, '배당', memo, m.A['NCI'], r0(d_t - d_p), f'비지배주주 {cls} 배당', tag=tag, nci='DIV')
        P.add(s, sec, '배당', memo, m.A['RE'], -r0(d_t), '종속기업 이익잉여금 감소 환원', tag=tag)
        if cls == '우선주':
            h = (m.pref[s]['pref'] or {}).get('h', 0)
            if abs(d_p - h * d_t) > max(m.tol, 1):
                P.checks.append((f'{s} 우선주 배당: 지배기업 수취액이 연결실체 보유 비율 x 지급총액과 다름(우선주 배당 결의 확인)', d_p - h * d_t, 'REVIEW'))
            P.info[s]['pref_paid'] = P.info[s].get('pref_paid', 0) + d_t
        else:
            if d_p:
                m.errors.append(f'배당: {s} 취득전 배당은 지배기업 수취액 0(취득일 전 결의, 이전 소유주 몫)')
            left = P.led[s].get('d0', 0)
            if d_t > left + max(m.tol, 1):
                m.errors.append(f'배당: {s} 취득전 배당 지급 {d_t:,.0f} 이 남은 취득 전 결의 배당 {left:,.0f} 보다 큼')
            P.led[s]['d0'] = max(left - d_t, 0)
        D += d_t
        Dp += d_p
    return D, Dp


def re_direct(P, s):
    """종속기업 이익잉여금 직접 변동(당기순이익·배당 밖, 차변 + 부호: 이익잉여금 감소 +). 잔액은 마감전이라 이익잉여금 변동 = 직접 변동 - 배당."""
    m = P.m
    T = P.tr[s]
    O = P.info[s]['open']
    # 자본 내부 대체(equity_reclass)로 이익잉여금이 받은 몫은 직접 변동에서 뺀다(연결 영향 없음, 비지배 배분 없음)
    return (sum(v - O['hist'].get(a, 0) for a, v in T['eq_hist'].items() if m.acc[a]['type'] == '자본-이익잉여금') - T['div_krw']
            + P.info[s].get('recl', 0))


RECL_KIND = '자본대체'


def equity_reclass(P, s, X=None, recon=False):
    """종속기업 자본 내부 대체(주식배당, 무상증자, 결손보전, 무상감자, 이익소각): 순자산 총액과 지분율이 그대로인 자본 항목 사이 대체(KC-NCI-018).

    R = 자본-기타 계정 당기 변동 합계(차변 +, 원화) + 유상 자본 변동 이벤트 K 합계. R 은 이익잉여금과 주고받은 금액이다
    (결손보전·무상감자 R > 0: 자본-기타 감소, 이익잉여금 증가. 주식배당 R < 0).
    분개(블록 = 종속기업): 자본-기타 계정 변동을 계정별로 되돌리고(유상 자본 변동 이벤트가 있으면 consol_events.post 가 되돌린다)
    차액 R 을 이익잉여금에. 연결 영향 없음, 비지배 배분 없음(re_direct 에서 R 을 뺀다). 다음 연도는 개시분개로 이월된다.
    받아들이는 조건: R 이 이익잉여금 직접 변동(당기순이익·배당 밖)과 크기가 같고 부호가 반대. 주식보상 등 다른 원인의 자본-기타 변동이 섞이면
    종전 처리(자동 처리 안 함) + REVIEW.
    재구성(recon, 이월 자료 없음)은 이익잉여금 누계 변동에 당기순이익이 섞여 있어 지분변동 시트 무상 자본변동 행(무상증자·주식배당·무상감자·결손보전)이
    기초 전에 있을 때만 받아들인다. 반환: 받아들인 R."""
    m = P.m
    if not recon and m.disposed_at.get((s, P.k)):
        return 0
    T = P.tr[s]
    O = P.info[s]['open']
    caps = [e for e in ((X or {}).get('cur') or []) if e['type'] in consol_events.CAPITAL]
    ra = T.get('ra', 1.0)
    k_tot = sum(r0(e['K_fc'] * (e['rate'] or ra)) for e in caps)
    accts = [a for a in dict.fromkeys(list(T['eq_hist']) + list(O['hist'])) if a in m.acc and m.acc[a]['type'] == '자본-기타']
    chg = {a: T['eq_hist'].get(a, 0) - O['hist'].get(a, 0) for a in accts}
    chg = {a: v for a, v in chg.items() if abs(v) >= 0.5}
    if not chg:
        return 0
    R = r0(sum(chg.values()) + k_tot)
    c = m.co[s]
    noop = (getattr(m, 'ev_noop', None) or {}).get(s, [])
    if recon:
        ok = any(e['date'] <= P.d for e in noop)
        why = '' if ok else '이월 자료가 없고 지분변동 시트 무상 자본변동 행도 없음'
    elif abs(R) < 0.5:
        ok, why = True, ''
    else:
        dre = re_direct(P, s)
        # 해외는 기능통화 보조 단위 끝전(0.01 씩 두 계정)까지 같은 금액으로 본다
        cent = 0.02 * max([ra] + [e['rate'] for e in caps + noop if e.get('rate')]) if m.co[s]['foreign'] else 0
        ok = abs(R + dre) <= max(m.tol, 1) + len(chg) + cent
        why = '' if ok else f'자본-기타 변동 {R:,.0f}(차변 +)이 이익잉여금 직접 변동 {dre:,.0f}(감소 +)으로 설명되지 않음'
    if not ok:
        if not caps:
            P.checks.append((f'{s} 자본-기타 계정 변동 {R:,.0f}(차변 +): 자본 내부 대체로 볼 수 없어 이 변동은 아직 자동 처리하지 않습니다({why}). '
                             '주식보상 등 다른 거래이면 수기조정으로 넣어 주시면 반영됩니다', R, 'REVIEW'))
        return 0
    tag = _tag(P, '당기', s)
    memo = f'{c["name"]} 자본 내부 대체(주식배당·무상증자·결손보전·무상감자) 제거, 연결 영향 없음'
    if not caps:
        for a, v in chg.items():
            P.add(s, '당기', RECL_KIND, memo, a, -v, '종속기업 자본 항목 변동 제거', tag=tag)
        if R:
            P.add(s, '당기', RECL_KIND, memo, m.A['RE'], R, '이익잉여금과 주고받은 금액 제거', tag=tag)
    P.info[s]['recl'] = R
    P.info[s]['recl_done'] = True
    P.checks.append((f'{s} 자본 내부 대체 {R:,.0f}(이익잉여금 몫, 차변 +; 자본-기타 계정 {len(chg)}개): 순자산·지분율이 그대로인 재분류로 보고 '
                     '상계 범위 안에서 제거(연결 영향 없음, KC-NCI-018)' + ('. 재구성: 지분변동 시트 무상 자본변동 행 기준' if recon else ''), R, 'INFO'))
    return R


def _re_transfer_accts(P, s):
    """이익잉여금 직접 변동을 기타포괄손익누계의 이익잉여금 대체로 볼 수 있는 계정(비재분류 OCI, 당기 변동 있음). consol_fs 와 같은 기준."""
    m = P.m
    T = P.tr[s]
    O = P.info[s]['open']
    return [a for a, v in T['eq_hist'].items() if m.acc[a]['type'] == '자본-OCI누계' and a != m.A['CTA']
            and m.disc_cls.get(m.acc[a]['disc'], {}).get('recycle_set') is False and abs(v - O['hist'].get(a, 0)) >= 0.5]


def open_diff_mode(m, s):
    """회사 시트 기초 이익잉여금 차이 처리 칸: 'eq'(자본, 기본) / 'pl'(당기손익) / None(허용값 밖)."""
    for r in (getattr(m, 'raw', None) or {}).get('회사', []):
        if s_(r[0]) == s:
            v = s_(r[OPEN_DIFF_COL]).replace(' ', '') if len(r) > OPEN_DIFF_COL else ''
            if v in ('', '자본', '자본직접', '자본변동표'):
                return 'eq'
            if v.startswith('당기손익') or v == '손익':
                return 'pl'
            return None
    return 'eq'


def open_diff(P, s):
    """종속기업 기초 이익잉여금이 전기 연결 이월값과 다를 때(종속기업 가결산 숫자로 전기 연결을 한 뒤 확정 숫자가 달라진 경우 등).

    기본(자본): 종전대로 이익잉여금 직접 변동으로 두고(자본변동표 그 밖의 변동, 비지배 몫은 nci_current) REVIEW.
    당기손익: 차이를 당기 손익(종속기업 전기 결산차이)으로 옮기고 그 종속기업 조정 순이익에 넣는다(비지배 몫은 순이익 귀속).
      근거: 수익·비용은 달리 정하지 않으면 당기손익(K-IFRS 제1001호 문단 88). 중요한 전기오류만 소급 재작성(제1008호 문단 42).
      분개(블록 = 종속기업): 차) 종속기업 전기 결산차이 X / 대) 이익잉여금 X (X = 이익잉여금 감소액, 증가면 반대)
    반환: (조정 순이익에 더할 금액(이익 +), 직접 변동에서 뺄 금액(re_direct 부호)). nci_current(dre_pl) 가 둘째 값을 직접 변동에서 뺀다."""
    m = P.m
    if P.info[s]['open']['src'] != '이월':
        return 0, 0
    if m.disposed_at.get((s, P.k)):
        # 처분 기간: 종속기업 재무상태표 입력을 쓰지 않고 처분일 순자산 = 기초 이월값 + 처분일까지 손익(consol_fx.translate)이라
        # 기초 이익잉여금 차이가 생기지 않는다. 전기 연결을 04_전기연결 이월 자료(가결산 숫자)로 받았으면 확정 숫자와의 차이가 처분손익에 빠진다
        if open_diff_mode(m, s) == 'pl' and (P.F - ONE) not in m.dates and (getattr(m, 'carry', None) or {}).get(P.F - ONE):
            P.checks.append((f'{s} 처분 연도: 처분손익은 전기 연결 이월 순자산으로 계산합니다. 전기 연결 뒤 종속기업 전기 숫자가 확정되며 달라졌다면 '
                             '그 차이는 자동으로 반영되지 않습니다. 차이가 있으면 수기조정(종속기업 전기 결산차이)으로 넣어 주시면 반영됩니다', 0, 'REVIEW'))
        return 0, 0
    dre = re_direct(P, s)
    if abs(dre) < 0.5:
        return 0, 0
    cand = _re_transfer_accts(P, s)
    mode = open_diff_mode(m, s)
    if mode is None:
        m.errors.append(f'회사 {s}: 기초 이익잉여금 차이 처리 칸은 자본/당기손익')
        return 0, 0
    if mode == 'eq':
        if not cand:
            P.checks.append((f'{s} 이익잉여금 직접 변동 {-dre:,.0f}(증가 +): 종속기업 기초 이익잉여금이 전기 연결 이월값과 다름(가결산 차이, 전기오류 가능). '
                             '자본변동표 그 밖의 변동으로 처리(당기순이익 미반영). 중요하지 않은 결산 차이는 당기손익이 원칙에 가까움'
                             '(K-IFRS 제1001호 문단 88, 제1008호 문단 42): 회사 시트 기초 이익잉여금 차이 처리 = 당기손익', -dre, 'REVIEW'))
        return 0, 0
    if cand:
        m.errors.append(f'회사 {s} 기준일{P.k + 1}: 기초 이익잉여금 차이 당기손익 처리와 기타포괄손익누계 이익잉여금 대체({", ".join(cand)})를 '
                        '같은 기간에 함께 계산할 수 없음(대체액을 나눌 근거 없음)')
        return 0, 0
    D = r0(dre)                 # 이익잉여금 감소 +
    X = -D                      # 당기손익 효과(이익 +)
    m.ensure(OPEN_DIFF_ACCT, '비용' if X < 0 else '수익', OPEN_DIFF_ACCT, role='기타비용' if X < 0 else '기타수익')
    memo = f'{m.co[s]["name"]} 기초 이익잉여금 차이(전기 연결 이월값 대비) 당기손익 처리'
    P.add(s, '당기', OPEN_DIFF_KIND, memo, OPEN_DIFF_ACCT, D, '종속기업 전기 결산차이(비현금 손익조정)', tag=P.fy, cf=OPEN_DIFF_ACCT)
    P.add(s, '당기', OPEN_DIFF_KIND, memo, m.A['RE'], -D, '기초 이익잉여금 이월값 복원', tag=P.fy)
    P.info[s]['open_diff'] = X
    P.checks.append((f'{s} 기초 이익잉여금 차이 {X:,.0f}(이익 +): 당기손익(종속기업 전기 결산차이)으로 처리하고 비지배 몫은 순이익으로 귀속. '
                     '중요한 전기오류면 소급 재작성 대상(K-IFRS 제1008호 문단 42), 검토', X, 'REVIEW'))
    return X, D


def _manual_nci(P):
    """06_수기조정 비지배 배분 칸. Y 행의 손익 계정 금액(이익 +)을 블록 종속기업별로 모아 돌려준다. period 가 그 종속기업 조정 순이익에
    넣어 nci_current 가 비지배 몫을 배분한다(K-IFRS 제1110호 문단 B94). 공란이고 비지배가 있는 종속기업 블록 손익이면 REVIEW."""
    m = P.m
    out, blank = {}, {}
    for e in m.manual[P.k]:
        s, a, f = e['co'], e['acct'], e.get('nci', '')
        pl = a in m.acc and m.acc[a]['type'] in PL
        if f not in ('', 'Y', 'N'):
            m.errors.append(f'수기조정 기준일{P.k + 1} {s or "공통"} {a}: 비지배 배분 칸은 Y/N')
            continue
        if f == 'Y':
            if s not in P.led or s == m.parent:
                m.errors.append(f'수기조정 기준일{P.k + 1} {s or "공통"} {a}: 비지배 배분 Y 는 그 기준일 연결 범위 안 종속기업 블록에만')
                continue
            if pl:
                out[s] = out.get(s, 0) - e['amt']
        elif f == '' and pl and s in P.led and (m.co[s].get('nci') or 0) > 0:
            blank[s] = blank.get(s, 0) - e['amt']
    for s, v in blank.items():
        if abs(v) >= 0.5:
            P.checks.append((f'{s} 블록 수기조정 손익 {v:,.0f}(이익 +): 비지배 배분 칸 공란이라 전액 지배기업 귀속. 종속기업 장부 손익 조정'
                             '(평가손실 환입, 누락 비용 등)이면 Y(K-IFRS 제1110호 문단 B94), 지배기업 몫만의 조정(영업권 손상, 지배기업 투자주식 손상 환원, '
                             '하향 거래)이면 N', v, 'REVIEW'))
    for s, v in out.items():
        if (m.co[s].get('nci') or 0) <= 0 and abs(v) >= 0.5:
            P.checks.append((f'{s} 블록 수기조정 비지배 배분 Y: 비지배지분이 없어 배분액 0', v, 'INFO'))
    return out


def nci_current(P, s, ni_adj, sec='당기', re_delta=False, dre_pl=0):
    """비지배지분: 당기순이익 몫(PPA·상향 미실현 반영)과 기타포괄손익 몫. re_delta=True 는 재구성용(이익잉여금 누적 변동 몫).
    dre_pl: 이익잉여금 직접 변동 중 당기손익으로 옮긴 금액(open_diff). 직접 변동에서 빼고 순이익(ni_adj)으로 배분한다."""
    m = P.m
    c = m.co[s]
    n = c['nci']
    T = P.tr[s]
    O = P.info[s]['open']
    tag = _tag(P, sec, s)
    ex = consol_structure.excl(m, P, s, re_delta)      # 다단계: 자기주식·공정가치 보유분 평가손익은 비지배 배분 밖
    dre = 0
    if not re_delta:
        # 이익잉여금 직접 변동(당기순이익·배당 밖, 예: 기타포괄손익누계의 이익잉여금 대체). 잔액은 마감전이라
        # 이익잉여금 변동 = 직접 변동 - 배당. 자본변동표 대체·그 밖 줄(consol_fs)과 비지배 몫 배분(nci='TR')에 쓴다
        dre = re_direct(P, s) - dre_pl + (ex['re_tr'] if ex else 0)    # 자기주식(FVOCI) 처분 이익잉여금 대체는 비지배 배분 밖(consol_structure)
        if abs(dre) >= 0.5:
            P.info[s]['dre'] = -dre
    pf = 'pref' in P.led[s]               # 우선주·기타 자본요소(U19, consol_pref)
    if n <= 0 and not pf:
        return 0, 0
    n_o = consol_pref.n_oci(m, s, P.led[s]) if pf else n
    y = r0(n_o * dre)
    if y:
        P.add(s, sec, '비지배지분', f'{c["name"]} 이익잉여금 직접 변동 중 비지배 몫', m.A['RE'], -y, f'직접 변동 {-dre:,.0f}', tag=tag)
        P.add(s, sec, '비지배지분', f'{c["name"]} 이익잉여금 직접 변동 중 비지배 몫', m.A['NCI'], y, '', tag=tag, nci='TR')
    dq = 0.0
    if pf and re_delta:
        x = r0(n * ni_adj)
        dq = consol_pref.reconstruct_open(P, s, c['acq'], P.d)
        P.led[s]['pref']['q'] += dq
    elif pf:
        x, det = consol_pref.nci_ni(P, s, ni_adj, P.d)
        P.info[s]['pref'] = det
    else:
        x = r0(n * ni_adj)
    lab = f'{n:.2%}' if not pf else f'보통주 {n:.2%}, 우선주 {1 - (m.pref[s]["pref"] or {}).get("h", 1):.2%}'
    P.add(s, sec, '비지배지분', f'{c["name"]} 당기순이익 중 비지배 몫 {lab}', m.A['RE'], x, f'조정 후 순이익 {ni_adj:,.0f}', tag=tag)
    P.add(s, sec, '비지배지분', f'{c["name"]} 당기순이익 중 비지배 몫 {lab}', m.A['NCI'], -x, '', tag=tag, nci='NI')
    oci = 0
    oci_tot = 0
    for a, v in sorted(T['eq_hist'].items()):
        t = m.acc[a]['type']
        if ex and a in ex['oci']:
            continue
        if t == '자본-OCI누계' or (re_delta and t == '자본-이익잉여금'):
            dlt = v - O['hist'].get(a, 0)
            if ex and re_delta and a == m.A['RE'] and ex['re_open']:
                dlt += ex['re_open']
            if re_delta and a == m.A['RE'] and P.info[s].get('recl'):
                dlt += P.info[s]['recl']          # 재구성: 자본 내부 대체로 이익잉여금이 받은 몫은 비지배 배분 밖(equity_reclass)
            if t == '자본-OCI누계':
                oci_tot -= dlt
            if pf and re_delta and a == m.A['RE']:
                # 재구성: 이익잉여금 누적 변동 중 우선주 몫 증가 dq 는 우선주 비지배 비율, 나머지는 보통주 비율
                n_p = 1 - (m.pref[s]['pref'] or {}).get('h', 1)
                y = r0(n * (dlt + dq) - n_p * dq)
            else:
                y = r0(n_o * dlt)
            if y:
                kindtag = 'OCI' if t == '자본-OCI누계' else 'RE'
                P.add(s, sec, '비지배지분', f'{c["name"]} 자본 변동({a}) 중 비지배 몫', a, -y, '', tag=tag)
                P.add(s, sec, '비지배지분', f'{c["name"]} 자본 변동({a}) 중 비지배 몫', m.A['NCI'], y, '', tag=tag, nci=kindtag)
                oci += y if kindtag == 'OCI' else 0
        elif (t == '자본-기타' and v != O['hist'].get(a, 0) and s not in getattr(P, 'ev_cap_subs', ())
              and not P.info[s].get('recl_done')):
            P.checks.append((f'{s} 자본 계정 {a} 이 기초(또는 취득일) 대비 변동: 종속기업 자본거래는 v2 범위', v - O['hist'].get(a, 0), 'REVIEW'))
    dcta = T['cta'] - T['cta_open']
    y = r0(n * dcta)
    if y:
        P.add(s, sec, '비지배지분', f'{c["name"]} 해외사업환산차이 중 비지배 몫', m.A['CTA'], -y, '', tag=tag, oci='SUB')
        P.add(s, sec, '비지배지분', f'{c["name"]} 해외사업환산차이 중 비지배 몫', m.A['NCI'], y, '', tag=tag, nci='OCI')
        oci += y
    if pf and not re_delta:
        consol_pref.close(P, s, oci_tot, -dre, P.info[s].get('pref_paid', 0))
    return x, oci


def ic_translation(m, k, e):
    """내부거래 양쪽 금액 차이 중 환산으로 설명되는 몫(앞 회사 - 뒤 회사, 표시통화)과 설명하지 못한 사유.

    거래통화 금액 F_a, F_b 와 장부 금액 A, B 에서 장부 환율 A/F_a, B/F_b 를 구하고 환산 몫 = F_b x (A/F_a - B/F_b) 로 잡는다
    (나머지 (F_a - F_b) x A/F_a 는 거래통화 금액이 다른 실제 불일치). 장부 환율이 05_환율 그 통화 환율(기말·평균, 전기말 포함)
    범위에서 5% 넘게 벗어나면 환산 차이로 보지 않는다."""
    d = r0(e['a_amt']) - r0(e['b_amt'])
    if 'ccy' not in e or not d:
        return 0, ''
    fa, fb, ccy = e['a_fc'], e['b_fc'], e['ccy']
    if ccy == m.pres:
        return 0, '거래통화가 표시통화와 같음'
    if not fa or not fb or fa * e['a_amt'] <= 0 or fb * e['b_amt'] <= 0:
        return 0, '거래통화 금액이 0 이거나 부호가 장부 금액과 다름'
    ref = [v for (c, kk, _), x in m.rates.items() if c == ccy and kk in (k, k - 1) for v in (x.get('close'), x.get('avg')) if v]
    if not ref:
        return 0, f'05_환율 에 {ccy} 환율이 없음'
    qa, qb = e['a_amt'] / fa, e['b_amt'] / fb
    if not all(min(ref) * 0.95 <= q <= max(ref) * 1.05 for q in (qa, qb)):
        return 0, f'장부 환율 {qa:,.4f}, {qb:,.4f} 이 {ccy} 환율 범위 밖'
    return (d if abs(fa - fb) < 0.005 else r0(fb * (qa - qb))), ''


def ic_diff(P, b, memo, e, bs):
    """내부거래 양쪽 금액이 다를 때 검토 계정 줄. 환산 차이(ic FXD)와 그 밖의 불일치(ic DIFF)를 나눈다."""
    m = P.m
    d = r0(e['a_amt']) - r0(e['b_amt'])
    if not d:
        return
    sg = 1 if bs else -1
    tr, why = ic_translation(m, P.k, e)
    what = '채권 - 채무' if bs else '비용 - 수익'
    if tr:
        a = IC_FX_BS if bs else IC_FX_PL
        m.ensure(a, '자산' if bs else '비용')
        P.add(b, '당기', '내부거래', memo, a, sg * tr, f'{what} 환산 차이({e["ccy"]} {e["b_fc"]:,.2f})', tag=P.fy, ic='FXD')
        P.checks.append((f'{memo}: 거래통화 금액으로 확인한 환산 차이 {sg * tr:,.0f} 을 {a} 로 둠. 적용 환율을 맞추거나 외화환산손익으로 정리할지 확인',
                         sg * tr, 'REVIEW'))
    if d - tr:
        a = IC_DIFF_BS if bs else IC_DIFF_PL
        m.ensure(a, '자산' if bs else '비용')
        P.add(b, '당기', '내부거래', memo, a, sg * (d - tr), f'{what} 불일치', tag=P.fy, ic='DIFF')
        if why:
            P.checks.append((f'{memo}: 환산 차이로 보지 않음({why})', sg * (d - tr), 'REVIEW'))


def ic_entries(P):
    m = P.m
    k = P.k

    def blk(a, b):
        for x in (a, b):
            if x != m.parent:
                return x
        return a
    for e in m.ic_bs[k]:
        b = blk(e['a_co'], e['b_co'])
        memo = f'{e["a_co"]} 채권 / {e["b_co"]} 채무 상계 {e["memo"]}'.strip()
        P.add(b, '당기', '내부거래', memo, e['b_acct'], r0(e['b_amt']), f'{e["b_co"]} 채무', tag=P.fy, ic='BS')
        P.add(b, '당기', '내부거래', memo, e['a_acct'], -r0(e['a_amt']), f'{e["a_co"]} 채권', tag=P.fy, ic='BS')
        ic_diff(P, b, memo, e, True)
    for e in m.ic_pl[k]:
        b = blk(e['a_co'], e['b_co'])
        memo = f'{e["a_co"]} 수익 / {e["b_co"]} 비용 상계 {e["memo"]}'.strip()
        P.add(b, '당기', '내부거래', memo, e['a_acct'], r0(e['a_amt']), f'{e["a_co"]} 수익', tag=P.fy, ic='PL')
        P.add(b, '당기', '내부거래', memo, e['b_acct'], -r0(e['b_amt']), f'{e["b_co"]} 비용', tag=P.fy, ic='PL')
        ic_diff(P, b, memo, e, False)
    # 내부거래차이 시트(M20): 회계사가 원인과 조정 계정을 적은 차이는 불일치 검토 계정에서 조정 계정으로 옮긴다.
    # 설명 금액이 실제 불일치와 다르면 남는 금액이 검토 계정에 남아 V06 FAIL 이 유지된다
    for x in (getattr(m, 'ic_exp', None) or [[]] * m.K)[k]:
        bs = x['bs']
        v = r0(x['amt'])
        if not v:
            continue
        b = blk(x['a_co'], x['b_co'])
        sg = 1 if bs else -1
        a = IC_DIFF_BS if bs else IC_DIFF_PL
        m.ensure(a, '자산' if bs else '비용')
        what = '채권 - 채무' if bs else '수익 - 비용'
        memo = f'{x["a_co"]} / {x["b_co"]} 내부거래 차이 정리({x["cause"]}) {x["memo"]}'.strip()
        # 현금흐름표: 수익비용 차이는 상계 줄과 같이 손익조정 태그를 달지 않는다(양쪽 장부 금액 차이는 이미 회사 현금흐름에 들어 있음).
        # 채권채무 차이를 손익 계정으로 옮기면 현금이 움직이지 않은 손익이므로 비현금 조정 태그를 단다
        pl_x = bs and m.acc.get(x['acct'], {}).get('type') in PL
        kw = dict(cf=x['acct']) if pl_x else {}
        P.add(b, '당기', '내부거래', memo, x['acct'], sg * v, f'{what} 차이 {v:,.0f} 조정 계정', tag=P.fy, ic='EXP', **kw)
        P.add(b, '당기', '내부거래', memo, a, -sg * v, '불일치 검토 계정에서 대체', tag=P.fy, ic='DIFF')
        P.checks.append((f'{memo}: {"채권채무" if bs else "수익비용"} 차이 {v:,.0f} 을 {x["cause"]} 사유로 {x["acct"]} 에 반영했습니다. '
                         '원인과 계정이 맞는지 검토 부탁드립니다', sg * v, 'REVIEW'))
        if pl_x:
            # 채권채무 차이를 손익 계정으로 옮긴 몫은 개별 장부에 없으므로 다음 연도 개시에 이익잉여금으로 이월하고 당기에 되돌린다
            P.ic_exp_rev.append(dict(b=b, acct=x['acct'], amt=sg * v, memo=memo))
    for x in (P.st or {}).get('ic_exp_rev') or []:
        b, v = x['b'], x['amt']
        if b not in m.co or not (in_scope(m, b, k) or b == m.parent):
            continue
        m.ensure(IC_DIFF_BS, '자산')
        memo = f'전기 {x["memo"]} 이월 및 환입'
        P.add(b, '개시', '내부거래', memo, m.A['RE'], v, '전기 조정 이익잉여금 이월', tag=_tag(P, '개시'), ic='REV')
        P.add(b, '개시', '내부거래', memo, IC_DIFF_BS, -v, '', tag=_tag(P, '개시'), ic='REV')
        P.add(b, '당기', '내부거래', memo, IC_DIFF_BS, v, '', tag=P.fy, ic='REV')
        P.add(b, '당기', '내부거래', memo, x['acct'], -v, '전기 조정 환입', tag=P.fy, ic='REV', cf=x['acct'])


def former_seller(P, seller, buyer):
    """전기 이전에 처분된 종속기업이 판매회사이고 매입회사가 연결실체에 남아 있는 미실현 조정(KC-CHG-022).
    처분 때 처분 블록이 남긴 조정(disposal, unrealized_kept)을 외부 판매·상각까지 이어서 실현한다. 귀속은 전액 지배."""
    m = P.m
    c = m.co.get(seller)
    return (seller != m.parent and c is not None and c.get('disp') is not None and c['disp'] < P.F
            and not in_scope(m, seller, P.k) and stays_in_group(P, buyer))


def unrealized_inventory(P):
    m = P.m
    k = P.k
    st_un = (P.st or {}).get('un_inv', {})
    st_tx = ((P.st or {}).get('un_tax') or {}).get('inv', {})
    P.un_tax.setdefault('inv', {})
    rows = {(e['seller'], e['buyer'], e['inv_acct'], e['cogs']): e for e in m.un_inv[k]}
    keys = list(dict.fromkeys(list(st_un.keys()) + list(rows.keys())))
    for key in keys:
        seller, buyer, inv, cogs = key
        if not (seller in m.co and buyer in m.co):
            m.errors.append(f'미실현_재고: 회사코드 {seller}/{buyer} 없음')
            continue
        former = key in st_un and former_seller(P, seller, buyer)
        if not former and not all(in_scope(m, x, k) or x == m.parent for x in (seller, buyer)):
            continue
        b = seller if seller != m.parent else buyer
        e = rows.get(key)
        dup = r0(e.get('dup', 0)) if e else 0
        u_k = r0(e['inv'] * e['margin']) - dup if e else 0
        if key in st_un:
            u_o = st_un[key]
        else:
            u_o = (r0(e['open']) - r0(e.get('dup_o', 0))) if (e and e['open']) else 0
            if u_o:
                # 상태 이월이 없고 기초 미실현만 입력된 경우 개시분개를 직접 만든다
                t = m.co[buyer]['tax']
                tx = dtax(u_o, t)
                memo = f'{seller}에서 {buyer}로 기초 재고 미실현이익 (입력값)'
                P.add(b, '개시', '미실현재고', memo, m.A['RE'], u_o - tx, '', tag=_tag(P, '개시'))
                P.add(b, '개시', '미실현재고', memo, m.A['DTA'], tx, '', tag=_tag(P, '개시'))
                P.add(b, '개시', '미실현재고', memo, inv, -u_o, '', tag=_tag(P, '개시'))
                if seller != m.parent and m.co[seller]['nci'] > 0:
                    y = r0(m.co[seller]['nci'] * (u_o - tx))
                    P.add(b, '개시', '미실현재고', memo + ' 비지배 배분', m.A['NCI'], y, '', tag=_tag(P, '개시'), nci='OPEN')
                    P.add(b, '개시', '미실현재고', memo + ' 비지배 배분', m.A['RE'], -y, '', tag=_tag(P, '개시'))
        t = m.co[buyer]['tax']
        # 기초 세효과는 인식 당시 세율(전기 이월값)로 되돌린다. 이월값이 없으면(구 이월 JSON, 입력 기초값) 당기 세율
        t_o = st_tx.get(key, t) if key in st_un else t
        direction = '하향' if seller == m.parent else '상향'
        if u_o:
            memo = f'{seller}에서 {buyer}로 기초 재고 미실현이익 실현({direction})'
            P.add(b, '당기', '미실현재고', memo, inv, u_o, '', tag=P.fy)
            P.add(b, '당기', '미실현재고', memo, cogs, -u_o, '', tag=P.fy, cf='재고자산의 감소(증가)')
            tx = dtax(u_o, t_o)
            P.add(b, '당기', '미실현재고', memo, m.A['DTA'], -tx, f'기초 인식 세율 {t_o:.2%}', tag=P.fy, dtside='PL')
            P.add(b, '당기', '미실현재고', memo, m.A['TAX'], tx, '', tag=P.fy, cf=m.A['TAX'])
        if u_k:
            memo = f'{seller}에서 {buyer}로 기말 재고 미실현이익 제거({direction})'
            P.add(b, '당기', '미실현재고', memo, cogs, u_k, f'기말 내부재고 {e["inv"]:,.0f} x 이익률 {e["margin"]:.2%}'
                  + (f' - 중복 평가충당금 {dup:,.0f}' if dup else ''), tag=P.fy,
                  cf='재고자산의 감소(증가)')
            P.add(b, '당기', '미실현재고', memo, inv, -u_k, '', tag=P.fy)
            tx = dtax(u_k, t)
            P.add(b, '당기', '미실현재고', memo, m.A['DTA'], tx, f'매입회사 세율 {t:.2%}', tag=P.fy, dtside='PL')
            P.add(b, '당기', '미실현재고', memo, m.A['TAX'], -tx, '', tag=P.fy, cf=m.A['TAX'])
        if seller != m.parent and not former:
            eff = (u_o - dtax(u_o, t_o)) - (u_k - dtax(u_k, t))
            P.adj[seller] = P.adj.get(seller, 0) + eff
            P.up_bal[seller] = P.up_bal.get(seller, 0) + (u_k - dtax(u_k, t))
        P.un_inv[key] = u_k
        P.un_tax['inv'][key] = t


def ppe_realized(e, cum):
    """유형자산 내부거래 미실현이익 G 중 실현 누계. 상각 자산: G x 누적 개월 / 내용연수.
    비상각 자산(내용연수 0): 외부 처분 전 0, 외부 처분 후 G(cum 은 처분 여부 0/1)."""
    G = r0(e['price'] - e['bv'])
    if e['life'] > 0:
        return r0(G * cum / e['life'])
    return G if cum else 0


def _ppe_x(e, t, tc, cap):
    """M20 추가 조정 누계: (연결 잔여 내용연수 추가 상각 d, 자본화 부대비용 c, 부대비용 상각 누계 xc).
    d = 판매회사 장부금액 x min(t, 잔여)/잔여 - 장부금액 x min(t, 매입 내용연수)/매입 내용연수 (t = 상각 개시일부터 개월, 상한 없음).
    부대비용은 자본화일부터 매입회사 내용연수로 상각한다고 보고 xc = c x min(tc, 내용연수)/내용연수."""
    L, R = e['life'], e.get('rlife')
    d = 0
    if R and L:
        bv = r0(e['bv'])
        d = r0(bv * min(t, R) / R) - r0(bv * min(t, L) / L)
    c = r0(e['cc']) if (e.get('cc') and cap) else 0
    xc = r0(c * min(tc, L) / L) if (c and L) else 0
    return d, c, xc


def ppe_parts(P, e):
    """기간말 내부 유형자산 조정 잔액: (자산 계정 조정, 누계액 계정 조정, 세전 미실현 합계). M20 추가 조정 포함."""
    G = r0(e['price'] - e['bv'])
    x = ppe_realized(e, P.un_ppe[e['no']])
    xx = (getattr(P, 'un_ppe_x', None) or {}).get(e['no']) or {}
    d, c, xc = xx.get('d', 0), xx.get('c', 0), xx.get('xc', 0)
    return -(G + c), x + xc - d, G - x + d + c - xc


def ppe_acct(e, d):
    """날짜 d 에 미실현 차액을 둘 자산 계정. 대체 행(M21)은 대체일부터 대체 후 자산 계정."""
    tr = e.get('tr')
    return tr['a1'] if tr and tr['date'] <= d else e['asset']


def _nondep_cum(e, d):
    """비상각 자산의 실현 상태(0 보유, 1 외부 처분) at 날짜 d."""
    return 1 if (e.get('ext') is not None and e['ext'] <= d) else 0


def unrealized_ppe(P):
    m = P.m
    k = P.k
    st_pp = (P.st or {}).get('un_ppe', {})
    st_tx = ((P.st or {}).get('un_tax') or {}).get('ppe', {})
    P.un_tax.setdefault('ppe', {})
    for e in m.un_ppe:
        seller, buyer = e['seller'], e['buyer']
        if e['date'] is None or e['date'] > P.d:
            continue
        former = e['no'] in st_pp and e['date'] < P.F and former_seller(P, seller, buyer)
        if not former and not all(x == m.parent or in_scope(m, x, k) for x in (seller, buyer)):
            continue
        b = seller if seller != m.parent else buyer
        G = r0(e['price'] - e['bv'])
        t = m.co[buyer]['tax']
        L = e['life']
        new = e['date'] >= P.F
        direction = '하향' if seller == m.parent else '상향'
        if new:
            cum_o = 0
        elif e['no'] in st_pp:
            cum_o = st_pp[e['no']]
        else:
            cum_o = min(months_between(e.get('ds') or e['date'], P.F - ONE, m.half), L) if L else _nondep_cum(e, P.F - ONE)
            if L and e.get('ext') is not None and e['ext'] < P.F:
                cum_o = L          # 상각 자산을 기초 전에 외부 처분: 전액 실현
            x_o = ppe_realized(e, cum_o)
            u_o = G - x_o
            tx = dtax(u_o, t)
            memo = f'{e["no"]} {seller}에서 {buyer}로 유형자산 미실현이익 기초 누적(재구성)'
            P.add(b, '개시', '미실현유형자산', memo, m.A['RE'], u_o - tx, '', tag=_tag(P, '개시'))
            P.add(b, '개시', '미실현유형자산', memo, m.A['DTA'], tx, '', tag=_tag(P, '개시'))
            a_o = ppe_acct(e, P.F - ONE)
            P.add(b, '개시', '미실현유형자산', memo, a_o, -G, '', tag=_tag(P, '개시'))
            if x_o:
                P.add(b, '개시', '미실현유형자산', memo, e['accum'] if L else a_o, x_o, '', tag=_tag(P, '개시'))
            if seller != m.parent and m.co[seller]['nci'] > 0:
                y = r0(m.co[seller]['nci'] * (u_o - tx))
                P.add(b, '개시', '미실현유형자산', memo + ' 비지배 배분', m.A['NCI'], y, '', tag=_tag(P, '개시'), nci='OPEN')
                P.add(b, '개시', '미실현유형자산', memo + ' 비지배 배분', m.A['RE'], -y, '', tag=_tag(P, '개시'))
            m.assumptions.append(('미실현_유형자산', e['no'], '전기 이월 자료 없어 거래일부터 재구성', u_o))
        ds = e.get('ds') or e['date']
        start = ds if new else max(ds, P.F)
        ext_now = bool(L) and e.get('ext') is not None and start <= e['ext'] <= P.d and cum_o < L
        if L:
            # 상각 자산을 매입회사가 외부 처분한 기간(U16): 처분일까지 상각 실현 후 남은 미실현 전액 실현
            mon = min(months_between(start, e['ext'] if ext_now else P.d, m.half), L - cum_o)
            cum_k = cum_o + max(mon, 0)
        else:
            # 비상각 자산(토지 등): 상각 실현 없음. 연결실체 밖으로 처분한 기간에 전액 실현
            cum_k = _nondep_cum(e, P.d)
            mon = cum_k - cum_o
        x_cur = ppe_realized(e, cum_k) - ppe_realized(e, cum_o)
        eff = 0
        if new:
            memo = f'{e["no"]} {seller}에서 {buyer}로 유형자산 처분이익 제거({direction})'
            P.add(b, '당기', '미실현유형자산', memo, e['gain'], G, f'매각대금 {e["price"]:,.0f} - 장부금액 {e["bv"]:,.0f}', tag=P.fy, cf=e['gain'])
            P.add(b, '당기', '미실현유형자산', memo, e['asset'], -G, '', tag=P.fy)
            eff -= G
        if x_cur and L:
            memo = f'{e["no"]} {seller}에서 {buyer}로 미실현이익 감가상각 실현 {mon}개월'
            P.add(b, '당기', '미실현유형자산', memo, e['accum'], x_cur, f'{G:,.0f} / {L}개월', tag=P.fy)
            P.add(b, '당기', '미실현유형자산', memo, e['dep'], -x_cur, '', tag=P.fy, cf=e['dep'])
            eff += x_cur
        if ext_now:
            x_cum = ppe_realized(e, cum_k)
            memo = f'{e["no"]} 판매 {seller} 매입 {buyer} 상각 자산 외부 처분({e["ext"].isoformat()}) 남은 미실현이익 실현'
            P.add(b, '당기', '미실현유형자산', memo, e['asset'], G, '연결실체 밖 처분: 제거했던 차액 환원', tag=P.fy)
            if x_cum:
                P.add(b, '당기', '미실현유형자산', memo, e['accum'], -x_cum, '상각 실현 누계 환원', tag=P.fy)
            if G - x_cum:
                P.add(b, '당기', '미실현유형자산', memo, e['gain'], -(G - x_cum), '남은 미실현이익을 처분손익으로 실현', tag=P.fy, cf=e['gain'])
            eff += G - x_cum
            cum_k = L
        elif x_cur and not L:
            memo = f'{e["no"]} {seller}에서 {buyer}로 비상각 자산 외부 처분({e["ext"].isoformat()}) 미실현이익 실현'
            P.add(b, '당기', '미실현유형자산', memo, e['asset'], x_cur, '연결실체 밖 처분으로 제거했던 차액 환원', tag=P.fy)
            P.add(b, '당기', '미실현유형자산', memo, e['gain'], -x_cur, '처분이익 계정으로 실현(매입회사 외부 처분손익 계정과 다르면 검토)',
                  tag=P.fy, cf=e['gain'])
            eff += x_cur
        tr = e.get('tr')
        if tr and tr['a1'] != tr['a0'] and P.F <= tr['date'] <= P.d:
            # 대체(M21): 대체일까지 대체 전 계정에 둔 미실현 차액(자본화 부대비용 포함)을 대체 후 계정으로 옮긴다
            amt = G + (r0(e['cc']) if e.get('cc') and e.get('cd') and e['cd'] < tr['date'] else 0)
            memo = f'{e["no"]} {seller}에서 {buyer}로 미실현 차액 대체({tr["date"].isoformat()}, {tr["a0"]}에서 {tr["a1"]}로)'
            P.add(b, '당기', '미실현유형자산', memo, tr['a0'], amt, '대체 전 계정 환원', tag=P.fy)
            P.add(b, '당기', '미실현유형자산', memo, tr['a1'], -amt, '대체 후 계정', tag=P.fy)
        u_o = 0 if new else G - ppe_realized(e, cum_o)
        u_k = G - ppe_realized(e, cum_k)
        if e.get('rlife') or e.get('cc'):
            # M20 추가 조정: 연결 잔여 내용연수 추가 상각, 매입회사 자본화 부대비용의 연결 비용 처리와 그 상각 취소
            st_x = (P.st or {}).get('un_ppe_x', {})
            sx = st_x.get(e['no'])
            t_o = 0 if new else (sx['t'] if sx else months_between(ds, P.F - ONE, m.half))
            t_k = t_o + months_between(start, P.d, m.half)
            cd = e.get('cd')
            cap_o = bool(cd) and cd < P.F
            cap_k = bool(cd) and cd <= P.d
            tc_o = (sx['tc'] if sx else min(months_between(cd, P.F - ONE, m.half), L)) if cap_o else 0
            tc_k = min(tc_o + months_between(P.F if cap_o else cd, P.d, m.half), L) if cap_k else 0
            d_o, c_o, xc_o = _ppe_x(e, t_o, tc_o, cap_o)
            d_k, c_k, xc_k = _ppe_x(e, t_k, tc_k, cap_k)
            uo_x = d_o + c_o - xc_o
            if not new and not sx and uo_x:
                memo = f'{e["no"]} {seller}에서 {buyer}로 연결 추가 조정 기초 재구성'
                tx = dtax(u_o + uo_x, t) - dtax(u_o, t)
                P.add(b, '개시', '미실현유형자산', memo, m.A['RE'], uo_x - tx, '', tag=_tag(P, '개시'))
                if tx:
                    P.add(b, '개시', '미실현유형자산', memo, m.A['DTA'], tx, '', tag=_tag(P, '개시'))
                if c_o:
                    P.add(b, '개시', '미실현유형자산', memo, ppe_acct(e, P.F - ONE), -c_o, '', tag=_tag(P, '개시'))
                if xc_o - d_o:
                    P.add(b, '개시', '미실현유형자산', memo, e['accum'], xc_o - d_o, '', tag=_tag(P, '개시'))
                if seller != m.parent and m.co[seller]['nci'] > 0:
                    y = r0(m.co[seller]['nci'] * (uo_x - tx))
                    P.add(b, '개시', '미실현유형자산', memo + ' 비지배 배분', m.A['NCI'], y, '', tag=_tag(P, '개시'), nci='OPEN')
                    P.add(b, '개시', '미실현유형자산', memo + ' 비지배 배분', m.A['RE'], -y, '', tag=_tag(P, '개시'))
                m.assumptions.append(('미실현_유형자산', e['no'], '전기 이월 자료 없어 추가 조정(잔여 내용연수·부대비용) 기초를 거래일부터 재구성', uo_x))
            if c_k and not cap_o:
                memo = f'{e["no"]} {seller}에서 {buyer}로 자본화 부대비용 연결 비용 처리'
                P.add(b, '당기', '미실현유형자산', memo, e['cc_acct'], c_k, f'{e["cd"].isoformat()} 자본화 {c_k:,.0f}', tag=P.fy, cf=e['cc_acct'])
                P.add(b, '당기', '미실현유형자산', memo, ppe_acct(e, cd), -c_k, '', tag=P.fy)
                eff -= c_k
            if xc_k - xc_o:
                memo = f'{e["no"]} {seller}에서 {buyer}로 자본화 부대비용 상각 취소 {tc_k - tc_o}개월'
                P.add(b, '당기', '미실현유형자산', memo, e['accum'], xc_k - xc_o, f'{c_k:,.0f} / {L}개월', tag=P.fy)
                P.add(b, '당기', '미실현유형자산', memo, e['dep'], -(xc_k - xc_o), '', tag=P.fy, cf=e['dep'])
                eff += xc_k - xc_o
            if d_k - d_o:
                memo = f'{e["no"]} {seller}에서 {buyer}로 연결 잔여 내용연수 {e["rlife"]}개월 추가 상각 {t_k - t_o}개월'
                P.add(b, '당기', '미실현유형자산', memo, e['dep'], d_k - d_o, f'장부금액 {r0(e["bv"]):,.0f} / {e["rlife"]}개월 - / {L}개월', tag=P.fy,
                      cf=e['dep'])
                P.add(b, '당기', '미실현유형자산', memo, e['accum'], -(d_k - d_o), '', tag=P.fy)
                eff -= d_k - d_o
            u_o += uo_x
            u_k += d_k + c_k - xc_k
            P.un_ppe_x[e['no']] = dict(t=t_k, tc=tc_k, d=d_k, c=c_k, xc=xc_k)
        # 일시적차이 변동분은 기초 인식 세율로, 기말 잔액의 세율 변동 재측정은 별도 줄(법인세비용 조정)로
        t_o = st_tx.get(e['no'], t) if (not new and e['no'] in st_pp) else t
        d_dt = dtax(u_k, t_o) - dtax(u_o, t_o)
        if d_dt:
            memo = f'{e["no"]} {seller}에서 {buyer}로 미실현이익 이연법인세'
            P.add(b, '당기', '미실현유형자산', memo, m.A['DTA'], d_dt, f'매입회사 세율 {t_o:.2%}', tag=P.fy, dtside='PL')
            P.add(b, '당기', '미실현유형자산', memo, m.A['TAX'], -d_dt, '', tag=P.fy, cf=m.A['TAX'])
            eff += d_dt
        d_rt = dtax(u_k, t) - dtax(u_k, t_o)
        if d_rt:
            memo = f'{e["no"]} {seller}에서 {buyer}로 미실현이익 이연법인세 세율 변동 재측정'
            P.add(b, '당기', '미실현유형자산', memo, m.A['DTA'], d_rt, f'기말 미실현 x (당기 세율 {t:.2%} - 기초 세율 {t_o:.2%})',
                  tag=P.fy, dtside='PL')
            P.add(b, '당기', '미실현유형자산', memo, m.A['TAX'], -d_rt, '', tag=P.fy, cf=m.A['TAX'])
            eff += d_rt
        if seller != m.parent and not former:
            P.adj[seller] = P.adj.get(seller, 0) + eff
            P.up_bal[seller] = P.up_bal.get(seller, 0) + (u_k - dtax(u_k, t))
        P.un_ppe[e['no']] = cum_k
        P.un_tax['ppe'][e['no']] = t


def outside_basis(P, s, target_zero=False):
    m = P.m
    c = m.co[s]
    if not c['ob']:
        return
    L = P.led[s]
    T = P.tr[s]
    p = c['share']
    na = sum(v for a, v in T['krw'].items() if (m.acc[a]['type'] if a in m.acc else '자산') in ('자산', '부채'))
    fvd_net = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
    ps = consol_pref.parent_share(m, P, s, na + fvd_net - P.up_bal.get(s, 0)) if 'pref' in L else None
    if ps is None:
        ca = r0(p * (na + fvd_net - P.up_bal.get(s, 0))) + L['gw_book'] - r0(L.get('gw_nci', 0.0) * L['gw_book'])
    else:
        ca = r0(ps) + L['gw_book']       # 우선주: 지배기업 몫 = 조정 순자산 - 비지배지분 독립식(consol_pref)
    ca -= 0 if target_zero else ob_downstream(P, s)     # 하향 미실현 차감(정책 outside_basis_downstream, KC-DTX-013)
    rate = tax_at(m, s, P.k, 'ob')
    rate = c['ob_rate'] if rate is None else rate
    target = 0 if target_zero else outside_basis_target(ca, c['ob_base'], rate)
    prev_rate = (((P.st or {}).get('subs') or {}).get(s) or {}).get('ob_rt')       # 직전 회계연도말 적용 세율(이월)
    if prev_rate is None:
        prev_rate = tax_at(m, s, P.k - 1, 'ob')
    delta = target - L['ob_book']
    P.info[s]['ob'] = dict(ca=ca, base=c['ob_base'], rate=rate, target=target, open=L['ob_book'])
    if not target_zero:
        if P.info[s]['open']['src'] == '재구성' and target and 'ob_open' not in c:
            m.assumptions.append(('투자 이연법인세', s, '전기말 투자 일시적차이 이연법인세 잔액 미입력, 0 에서 시작해 누적액 전부를 당기에 인식', -target))
            P.checks.append((f'{s} 투자 일시적차이 이연법인세: 전기말 잔액 자료가 없어 누적액 {-target:,.0f}(부채 +)을 모두 당기 법인세비용과 기타포괄손익에 '
                             '두었습니다. 전기말 잔액을 회사 시트 끝 두 칸에 넣어 주시면 당기 변동만 인식합니다', -target, 'REVIEW'))
    re_oci = {}
    Q = {}
    if not target_zero:
        for e in P.E:
            if e['blk'] == s and e['sec'] == '개시' and e['kind'] == '외부차이이연법인세' and m.acc.get(e['acct'], {}).get('type') == '자본-OCI누계':
                Q[e['acct']] = Q.get(e['acct'], 0) + e['amt']
        if prev_rate and abs(prev_rate - rate) > 1e-12:
            re_oci = {a: r0(v * rate / prev_rate) - v for a, v in Q.items()}
            re_oci = {a: v for a, v in re_oci.items() if v}
        elif prev_rate is None and any(Q.values()):
            P.checks.append((f'{s} 투자 일시적차이 이연법인세: 이월 자료에 전기 적용 세율이 없습니다. 세율이 바뀌었다면 기간별세율 시트에 기준일 번호 0 으로 '
                             '전기 세율을 넣어 주십시오(기타포괄손익으로 인식했던 몫을 나누는 데 씁니다)', sum(Q.values()), 'REVIEW'))
    if not delta and not re_oci:
        return
    sec = '처분' if target_zero else '당기'
    tag = _tag(P, sec, s)
    memo = f'{c["name"]} 투자 일시적차이 이연법인세 (장부금액 {ca:,.0f} - 세무기준액 {c["ob_base"]:,.0f})'
    oci_parts = P.info[s].get('oci_parent', {})
    q_tot = 0
    if not target_zero:
        for a, v in oci_parts.items():
            q = r0(rate * v)
            if q:
                P.add(s, sec, '외부차이이연법인세', memo, a, q, '기타포괄손익 변동분 세효과', tag=tag, oci='OB')
                P.add(s, sec, '외부차이이연법인세', memo, m.A['DTL'], -q, '', tag=tag, dtside='OCI')
                q_tot += q
    if re_oci:
        # 세율 변동: 전에 기타포괄손익으로 인식한 세효과 몫은 기타포괄손익으로 다시 잰다(제1012호 문단 60, 61A, 일반기업회계기준 제22장 문단 22.47, 22.48)
        P.info[s]['ob'].update(prev_rate=prev_rate, oci_re={a: [Q[a], v] for a, v in re_oci.items()})
        for a, v in re_oci.items():
            P.add(s, sec, '외부차이이연법인세', memo, a, v, f'기타포괄손익 인식분 세율 변동 {prev_rate:.2%}에서 {rate:.2%}로', tag=tag, oci='OB')
            P.add(s, sec, '외부차이이연법인세', memo, m.A['DTL'], -v, '기타포괄손익 인식분 세율 변동', tag=tag, dtside='OCI')
            q_tot += v
    rest = delta + q_tot
    if rest:
        if target_zero:
            # 처분으로 소멸하는 투자 일시적차이 이연법인세는 법인세비용으로 되돌린다. 비현금 손익이므로 CF 손익조정 태그를 붙인다
            P.add(s, sec, '외부차이이연법인세', memo, m.A['DTL'], rest, '처분으로 소멸', tag=tag, dtcat='외부차이')
            P.add(s, sec, '외부차이이연법인세', memo, m.A['TAX'], -rest, '처분으로 소멸한 이연법인세 법인세비용 조정', tag=tag, cf=m.A['TAX'])
        else:
            P.add(s, sec, '외부차이이연법인세', memo, m.A['DTL'], rest, f'세율 {rate:.2%}', tag=tag, dtside='PL')
            P.add(s, sec, '외부차이이연법인세', memo, m.A['TAX'], -rest, '', tag=tag, cf=m.A['TAX'])
    L['ob_book'] = target


def outside_basis_present(P):
    """투자 일시적차이 이연법인세의 표시 계정(K-IFRS 제1012호 문단 74, 일반기업회계기준 제22장 문단 22.55).

    외부차이는 투자자(지배기업) 과세주체의 일시적차이다. 다른 과세주체인 종속기업의 이연법인세부채·자산과 상계하지 않도록
    지배기업 과세주체 안의 외부차이 순액(종속기업 합계)이 자산이면 이연법인세자산 계정, 부채면 이연법인세부채 계정에 둔다.
    블록별 외부차이 잔액 중 이연법인세자산 계정 몫을 목표에 맞추는 재분류 줄(분개 종류 외부차이이연법인세, 롤포워드 순액 0)."""
    m = P.m
    blocks = [s for s in P.scope[1:] if m.co[s]['ob']]
    if not blocks:
        return
    net = sum(P.led[s]['ob_book'] for s in blocks)
    for s in blocks:
        L = P.led[s]
        cur = sum(e['amt'] for e in P.E if e['blk'] == s and e['kind'] == '외부차이이연법인세' and e['acct'] == m.A['DTA'])
        want = L['ob_book'] if net > 0 else 0
        r = want - cur
        if not r:
            continue
        disposed = 'disp' in P.info.get(s, {})
        sec = '처분' if disposed else '당기'
        tag = _tag(P, sec, s)
        memo = f'{m.co[s]["name"]} 투자 일시적차이 이연법인세 표시: 지배기업 과세주체 순액 {net:,.0f} ' + ('자산' if net > 0 else '부채')
        kw = dict(dtcat='외부차이') if disposed else dict(dtside='PL')
        P.add(s, sec, '외부차이이연법인세', memo, m.A['DTA'], r, '과세주체가 다른 종속기업 이연법인세와 상계하지 않음', tag=tag, **kw)
        P.add(s, sec, '외부차이이연법인세', memo, m.A['DTL'], -r, '', tag=tag, **kw)


def oci_recycle(m, a):
    """OCI 누계 계정의 처분 시 재분류 여부. 해외사업환산손익 역할 계정은 재분류.
    그 밖은 공시계정 시트 OCI 재분류 칸(재분류/비재분류)으로 판별하고, 공란이면 None(판별 불가)."""
    if a == m.A['CTA']:
        return True
    x = m.disc_cls.get(m.acc[a]['disc']) if a in m.acc else None
    return x.get('recycle_set') if x else None


def stays_in_group(P, x):
    """기준일 P.d 에 연결실체에 남는 회사인지(지배기업, 또는 범위 안이고 이번 기간에 처분되지 않은 종속기업)."""
    m = P.m
    return x == m.parent or (in_scope(m, x, P.k) and not m.disposed_at.get((x, P.k), False))


def unrealized_kept(P, s):
    """처분 종속기업 s 가 판매회사인 내부거래 미실현 조정 중 매입회사가 연결실체에 남는 것(KC-CHG-022).

    그 자산은 연결실체 밖으로 나가지 않았으므로 처분 블록에서 제거하지 않고 외부 판매·상각 때까지 유지한다.
    반환 ({(분개 종류, 계정): 블록 s 에 남길 부호 금액}, 세전 미실현 합계). 금액은 기간말 미실현(un_inv, un_ppe) 기준."""
    m = P.m
    keep = {}
    u_tot = 0

    def put(kind, a, v):
        if v:
            keep[(kind, a)] = keep.get((kind, a), 0) + v
    for key, u in P.un_inv.items():
        seller, buyer, inv, _ = key
        if seller != s or buyer == s or not u or not stays_in_group(P, buyer):
            continue
        t = P.un_tax.get('inv', {}).get(key, m.co[buyer]['tax'])
        put('미실현재고', inv, -u)
        put('미실현재고', m.A['DTA'], dtax(u, t))
        u_tot += u
    for e in m.un_ppe:
        if e['seller'] != s or e['buyer'] == s or e['no'] not in P.un_ppe or not stays_in_group(P, e['buyer']):
            continue
        a_adj, x, u = ppe_parts(P, e)
        if not u:
            continue
        t = P.un_tax.get('ppe', {}).get(e['no'], m.co[e['buyer']]['tax'])
        put('미실현유형자산', ppe_acct(e, P.d), a_adj)
        put('미실현유형자산', e['accum'] if e['life'] else ppe_acct(e, P.d), x)
        put('미실현유형자산', m.A['DTA'], dtax(u, t))
        u_tot += u
    return keep, u_tot


def disposal(P, s):
    """처분(지배력 상실): 종속회사 관련 재무상태표 조정을 모두 걷고 차액을 처분손익으로.

    지배 몫 OCI 누계는 항목별로: 재분류 대상(해외사업환산차이, 위험회피 등)은 처분손익으로 재분류,
    재분류 비대상(재평가잉여금 등)은 이익잉여금으로 직접 대체 (제1110호 문단 B99). 판별 불가는 이익잉여금 대체 + REVIEW.

    잔여지분(지분변동 시트 지배력상실 행, c['loss'], 잔여 지분율 r > 0. 처분 지분율 d = p - r)
      잔여 투자 목표 금액 T_R: K-IFRS 상실일 공정가치(제1110호 문단 25),
        일반기업회계기준 상실 시점 장부금액 승계 = (연결상 순자산 지배 몫 + 영업권) x r/p (일반기업회계기준 제4장 문단 4.16)
      분개: 차) 잔여지분 연결 계정 T_R / 대) 지배기업 장부 잔여지분 계정 B_R(지배기업 장부금액). 차액은 처분손익(대차 차액)에 들어간다
      OCI: K-IFRS 전액, 일반기업회계기준 정책 pro_rata 면 d/p 만 실현하고 r/p 는 연결 기타포괄손익누계에 남긴다(제4장 문단 4.15)
      연결 처분손익 G_con = 지배기업 장부 처분손익 G_sep - 대차 차액(종속기업처분손익 조정)
    """
    m = P.m
    c = m.co[s]
    T = P.tr[s]
    tag = _tag(P, '처분', s)
    memo = f'{c["name"]} 처분({c["disp"].isoformat()}) 지배력 상실, 순자산·영업권·비지배지분 제거'
    m.ensure(m.A['DISP'], '비용', '기타비용', role='종속기업처분손익')
    lo = c.get('loss')
    agg = {}
    for e in P.E:
        if e['blk'] != s:
            continue
        a = e['acct']
        t = m.acc[a]['type'] if a in m.acc else '자산'
        if t in ('자산', '부채') or a == m.A['NCI'] or a == c['inv_acct']:
            agg[a] = agg.get(a, 0) + e['amt']
    keep, u_kept = unrealized_kept(P, s)
    for (_, a), v in keep.items():
        agg[a] = agg.get(a, 0) - v
    lines = []
    for a, v in agg.items():
        if v:
            cat = 'PPA' if a == m.A['DTL'] else None
            lines.append((a, -v, '연결조정 잔액 제거', cat))
    lines.append((TECH_DISPOSAL, -T['krw'].get(TECH_DISPOSAL, 0), '처분일 순자산(재구성) 제거', None))
    loc = None
    f_oci = 1
    if lo:
        loc = _loss_retained(P, s, lo, agg, T)
        f_oci = loc['f_oci']
        for a, v, sub in loc['lines']:
            lines.append((a, v, sub, None))
    cta = T['krw'].get(m.A['CTA'], 0) + sum(e['amt'] for e in P.E if e['blk'] == s and e['acct'] == m.A['CTA'])
    cta_x = r0(cta * f_oci) if f_oci != 1 else cta
    if cta_x:
        lines.append((m.A['CTA'], -cta_x, '해외사업환산차이 지배 몫 당기손익 재분류' + (' (처분비율 d/p)' if f_oci != 1 else ''), 'RECYCLE'))
    oci_accts = [a for a in T['krw'] if a in m.acc and m.acc[a]['type'] == '자본-OCI누계' and a != m.A['CTA']]
    oci_accts += [a for a in dict.fromkeys(e['acct'] for e in P.E if e['blk'] == s)
                  if a in m.acc and m.acc[a]['type'] == '자본-OCI누계' and a != m.A['CTA'] and a not in oci_accts]
    rec_tot, tr_tot, keep_oci = 0, 0, {}
    for a in oci_accts:
        net = T['krw'].get(a, 0) + sum(e['amt'] for e in P.E if e['blk'] == s and e['acct'] == a)
        if not net:
            continue
        if f_oci != 1:
            x = r0(net * f_oci)
            keep_oci[a] = net - x
            net = x
            if not net:
                continue
        rc = oci_recycle(m, a)
        if rc:
            lines.append((a, -net, '기타포괄손익(재분류 대상) 지배 몫 당기손익 재분류', 'RECYCLE'))
            rec_tot += net
        else:
            lines.append((a, -net, '기타포괄손익(재분류 비대상) 이익잉여금 직접 대체', None))
            lines.append((m.A['RE'], net, '', None))
            tr_tot += net
            if rc is None:
                P.checks.append((f'{s} 처분: OCI 계정 {a} 의 재분류 여부 판별 불가(공시계정 시트 OCI 재분류 칸 공란), 이익잉여금 대체로 계산',
                                 -net, 'REVIEW'))
    for a, x, sub, cat in lines:
        kw = {}
        if cat == 'RECYCLE':
            kw['oci'] = 'RECYCLE'
        elif cat:
            kw['dtcat'] = cat
        if a == m.A['NCI']:
            kw['nci'] = 'DISP'
        P.add(s, '처분', '처분', memo, a, x, sub, tag=tag, **kw)
    plug = -sum(x for _, x, _, _ in lines)
    P.add(s, '처분', '처분', memo, m.A['DISP'], plug, '연결 처분손익 조정 = 대차 차액', plug=True, tag=tag, cf=m.A['DISP'])
    P.info[s]['disp'] = dict(plug=plug, cta=cta, nci=-agg.get(m.A['NCI'], 0), oci_recycle=-rec_tot, oci_transfer=-tr_tot)
    if keep:
        # 이월(make_carry)과 결과 JSON 용: (분개 종류, 계정)별 남긴 잔액
        P.info[s]['disp']['keep'] = [[kind, a, v] for (kind, a), v in keep.items()]
        P.checks.append((f'{s} 처분: 연결실체에 남는 회사가 보유한 내부거래 자산의 미실현손익 조정(세전 {u_kept:,.0f}, 세효과 포함)은 '
                         '처분 블록에서 제거하지 않고 외부 판매·상각 때까지 유지(KC-CHG-022, 기준서 명문 없음)', u_kept, 'REVIEW'))
    if loc is not None:
        loc.pop('lines')
        loc.update(cta_rec=-cta_x, cta_keep=cta - cta_x, oci_keep=keep_oci, G_con=loc['G_sep'] - plug, plug=plug)
        P.info[s]['disp']['loc'] = loc
        _loss_checks(P, s, lo, loc)
    elif c.get('retained'):
        P.checks.append((f'{s} 처분 후 잔여 지분율 {c["retained"]:.2%}: 지분변동 시트 지배력상실 행(잔여지분 분류·공정가치)이 없어 '
                         '전부 처분으로 계산함(처분손익·잔여 투자 재검토)', c['retained'], 'REVIEW'))


def _loss_retained(P, s, lo, agg, T):
    """지배력상실 행의 잔여지분 금액. 반환 dict(lines=[(계정, 부호 금액, 보조메모)], 금액 내역)."""
    m = P.m
    c = m.co[s]
    pol = m.policy
    p, r, d = lo['p'], lo['r'], lo['d']
    GW, inv = m.A['GW'], c['inv_acct']
    na_c = T['krw'].get(TECH_DISPOSAL, 0) + sum(v for a, v in agg.items() if a not in (GW, inv, m.A['NCI'])
                                                and (m.acc[a]['type'] if a in m.acc else '자산') in ('자산', '부채'))
    gw = agg.get(GW, 0)
    nci = -agg.get(m.A['NCI'], 0)
    na_p = na_c - nci                       # 연결상 순자산 중 지배 몫(공정가치 차액 순액, 상향 미실현 차감 포함, 영업권 제외)
    # 지배기업 장부: 처분 직전 투자주식 장부금액과 처분 후 잔여지분 장부금액 B_R
    eqm = P.info[s].get('eqm')
    book_before = eqm['book'] if eqm else c['cons']
    if lo['bv_sep'] is not None:
        b_r, b_src = lo['bv_sep'], '입력'
    elif eqm:
        x = (m.eqm.get(s) or {}).get(P.k) or {}
        if x.get('book') is not None:
            b_r, b_src = x['book'], '지분법 시트 기말 장부금액'
        else:
            b_r, b_src = r0(book_before * r / p), '처분일 지분법 장부금액 x r/p'
    else:
        b_r, b_src = r0(c['cons'] * r / p), '취득대가 x r/p'
    fair = consol_policy.loss_retained_fair_value(pol)
    if r > 0:
        t_r = r0(lo['fv']) if fair else r0((na_p + gw) * r / p)
    else:
        t_r = 0
    lines = []
    if r > 0:
        lines.append((lo['acct_con'], t_r, '잔여지분 인식(' + ('상실일 공정가치' if fair else '상실 시점 장부금액 승계') + ')'))
        lines.append((lo['acct_sep'], -r0(b_r), '지배기업 장부 잔여지분 장부금액 대체'))
    f_oci = d / p if (r > 0 and consol_policy.loss_oci_pro_rata(pol)) else 1
    # 지배기업 장부 처분손익: 처분손익 계정 입력이 있으면 장부 잔액, 없으면 처분대가 - (처분 직전 장부금액 - 잔여 장부금액)
    g_sep_calc = r0(lo['C'] - (book_before - b_r))
    g_sep, g_src = g_sep_calc, '계산'
    shared = []
    if lo['gain_acct']:
        # 같은 기간 다른 처분 건(일부처분, 다른 종속기업 지배력상실)이 같은 계정을 쓰면 잔액 전체를 이 건 손익으로 보지 않는다
        for s2, evs in (getattr(m, 'events', None) or {}).items():
            shared += [f'{s2} 일부처분' for e in evs if e['type'] == 'SELL' and e['gain_acct'] == lo['gain_acct'] and P.F <= e['date'] <= P.d]
        shared += [f'{s2} 지배력상실' for s2, l2 in (getattr(m, 'losses', None) or {}).items()
                   if s2 != s and l2['gain_acct'] == lo['gain_acct'] and P.F <= l2['date'] <= P.d]
    if lo.get('gain_in') is not None:
        g_sep, g_src = r0(lo['gain_in']), '건별 입력'
    elif lo['gain_acct'] and lo['gain_acct'] in m.acc and not shared:
        g_sep, g_src = -m.bal[m.parent][P.k].get(lo['gain_acct'], 0), '지배기업 장부 잔액'
    elif shared:
        g_src = '계산, 계정 공유'
        P.checks.append((f'{s} 지배력 상실: 지배기업 장부 처분손익 계정 {lo["gain_acct"]} 을 같은 기간 {", ".join(shared)} 과 함께 써 잔액 전체를 '
                         f'이 건 손익으로 보지 않음. 처분대가 - (처분 직전 장부금액 - 잔여 장부금액) = {g_sep_calc:,.0f} 사용. '
                         '지분변동 시트 지배기업 장부 처분손익 금액(건별) 칸 입력 권장', g_sep_calc, 'REVIEW'))
    return dict(lines=lines, p=p, r=r, d=d, C=lo['C'], cash=lo['cash'], cls=lo['cls'], fv=lo['fv'], fair=fair, na_c=na_c, nci=nci, na_p=na_p,
                gw=gw, t_r=t_r, b_r=r0(b_r), b_src=b_src, book_before=book_before, acct_con=lo['acct_con'], acct_sep=lo['acct_sep'],
                f_oci=f_oci, G_sep=g_sep, G_sep_src=g_src, G_sep_calc=g_sep_calc, basis=lo['basis'], w=lo['w'], std=lo['std'])


def _loss_checks(P, s, lo, loc):
    m = P.m
    c = m.co[s]
    r = loc['r']
    P.checks.append((f'{s} 지배력 상실: 처분 {loc["d"]:.2%}(처분 전 {loc["p"]:.2%}, 잔여 {r:.2%}), 연결 처분손익 {loc["G_con"]:,.0f} = '
                     f'지배기업 장부 처분손익 {loc["G_sep"]:,.0f}({loc["G_sep_src"]}) - 조정 {loc["plug"]:,.0f}'
                     + (f', 잔여지분 {loc["cls"]} {loc["t_r"]:,.0f}(지배기업 장부 {loc["b_r"]:,.0f}, {loc["b_src"]})' if r > 0 else ''),
                     loc['G_con'], 'INFO'))
    eq_ret = loc['cls'] in ('관계기업', '공동기업')
    if r > 0 and loc['fair'] and eq_ret:
        P.checks.append((f'{s} 지배력 상실 잔여지분 {loc["cls"]}: 지분법 시작 금액 = 상실일 공정가치 {loc["t_r"]:,.0f}(이월 JSON 에 기록). '
                         '상실일 이후 기말까지 지분법은 관계기업 시트 같은 기준일 행으로 계산(retained_equity_method)', loc['t_r'], 'INFO'))
    if r > 0 and not loc['fair']:
        P.checks.append((f'{s} 지배력 상실 잔여지분: 상실 시점 장부금액 {loc["t_r"]:,.0f} 을 취득원가로 승계(일반기업회계기준 제4장 문단 4.16). '
                         + ('상실일 이후 지분법은 관계기업 시트 같은 기준일 행으로 계산' if eq_ret else
                            '이후 금융자산 회계처리는 엔진 범위 밖(다음 연도 REVIEW)'), loc['t_r'], 'INFO'))
    if r > 0 and c['ob']:
        P.checks.append((f'{s} 지배력 상실: 종속기업 투자 일시적차이 이연법인세는 처분으로 소멸 처리. 잔여지분(관계기업·금융자산) 투자 일시적차이 '
                         f'이연법인세(잔여지분 {loc["t_r"]:,.0f} 기준) 재계산은 미반영, 검토', loc['t_r'], 'REVIEW'))
    if loc['basis'] in ('daily', 'ratio'):
        P.checks.append((f'{s} 지배력 상실 상실일 순자산 근거 {consol_events.LOSS_BASIS_NAME[loc["basis"]]}: 잔액 손익 x {loc["w"]:.4f} 만 연결 손익에 포함. '
                         '회사 현금흐름표는 조정하지 않으므로 상실일까지 현금흐름인지 확인', loc['w'], 'REVIEW'))
    if loc['basis'] == 'nearest':
        P.checks.append((f'{s} 지배력 상실 순자산을 상실일과 가장 가까운 재무상태표로 계산: 그 사이 유의적 거래·사건 반영 확인'
                         + ('(일반기업회계기준 제4장 문단 실4.36)' if loc['std'] != consol_policy.STD_IFRS else ''), 0, 'REVIEW'))
    eqm = P.info[s].get('eqm')
    if r > 0 and eqm and (eqm['ceq'] or eqm['ceq_open'] or eqm['req'] or eqm['req_open']):
        P.checks.append((f'{s} 지배력 상실: 지분법 장부 종속기업의 지분법자본변동·지분법이익잉여금변동 누계 중 잔여 몫은 지배기업 장부에 남는다. '
                         '연결 기타포괄손익 잔여 몫과 겹치지 않는지 검토', 0, 'REVIEW'))
    if r > 0 and lo['bv_sep'] is None and s in (getattr(m, 'events', None) or {}):
        P.checks.append((f'{s} 지배력 상실: 이전 지분변동이 있는데 지배기업 장부 잔여지분 장부금액을 자동 계산({loc["b_src"]}). 입력 칸 확인',
                         loc['b_r'], 'REVIEW'))
    if loc['G_sep_src'] != '계산' and abs(loc['G_sep'] - loc['G_sep_calc']) > max(m.tol, 1):
        P.checks.append((f'{s} 지배력 상실: 지배기업 장부 처분손익 {loc["G_sep"]:,.0f} 이 처분대가 - (처분 직전 장부금액 {loc["book_before"]:,.0f} - '
                         f'잔여 장부금액 {loc["b_r"]:,.0f}) = {loc["G_sep_calc"]:,.0f} 과 다름(잔여지분 장부금액 입력 확인)',
                         loc['G_sep'] - loc['G_sep_calc'], 'REVIEW'))
    if loc['f_oci'] != 1 and (loc['cta_keep'] or any(loc['oci_keep'].values())):
        P.checks.append((f'{s} 지배력 상실: 기타포괄손익 누계 중 잔여 몫(r/p) {loc["cta_keep"] + sum(loc["oci_keep"].values()):,.0f} 은 '
                         '연결 기타포괄손익누계에 남김(잔여 투자와 함께, 이후 지분법 누계)', loc['cta_keep'], 'INFO'))


def retained_equity_method(P):
    """지배력 상실 연도의 잔여지분(관계기업·공동기업) 지분법: 상실일 다음부터 기말까지(K-IFRS 제1110호 문단 25 (2): 잔존 투자는 관련 기준서에
    따라 후속 회계처리). 관계기업 모듈 경로를 그대로 쓴다: 다음 연도 이월과 같은 시작 금액(retained: 상실일 공정가치 또는 장부금액 승계,
    상실일 순자산, 공정가치 차액 잔여분)으로 consol_assoc 의 잔여지분 시작(_init_retained)과 지분법 계산(_one)을 부른다.
    입력: 관계기업 시트 그 종속기업 코드·같은 기준일 행. 순자산(기말)과 당기순이익(상실일 이후분)은 필수(잔액 시트는 상실일까지 숫자라 쓰지 않음),
    기타포괄손익 누계 칸 공란은 0(상실일 이후 변동만 입력). 행이 없으면 계산하지 않고 REVIEW."""
    m = P.m
    for s in P.scope[1:]:
        loc = (P.info[s].get('disp') or {}).get('loc') or {}
        if not loc.get('r') or loc.get('cls') not in ('관계기업', '공동기업'):
            continue
        c = m.co[s]
        if c['disp'] >= P.d:
            continue                    # 기준일 당일 상실: 이후 기간 없음
        row = (getattr(m, 'asc_rows', None) or {}).get((s, P.k))
        if not (consol_assoc.active(m) and consol_assoc.handles_retained(m, s) and row):
            P.checks.append((f'{s} 지배력 상실({c["disp"].isoformat()}) 잔여지분 {loc["cls"]} {loc["r"]:.2%}: 상실일 이후 {P.d.isoformat()} 까지 지분법 미반영'
                             '(K-IFRS 제1110호 문단 25). 관계기업 시트에 같은 기준일 행(기말 순자산, 상실일 이후 당기순이익) 입력', loc['t_r'], 'REVIEW'))
            continue
        if row.get('na') is None or row.get('ni') is None:
            m.errors.append(f'관계기업 시트 {s} 기준일{P.k + 1}: 지배력 상실 연도 잔여지분 행은 순자산(기말)과 당기순이익(상실일 이후분) 필수'
                            '(잔액 시트는 상실일까지 종속기업 숫자)')
            continue
        for key in ('R', 'N'):
            if row.get(key) is None:
                row[key] = 0.0
        ret = dict(date=c['disp'].isoformat(), cls=loc['cls'], r=loc['r'], acct=loc['acct_con'], start=loc['t_r'])
        ret.update(consol_assoc.retained_extra(P, s))
        x = m.assoc[s]
        st0 = P.st
        P.st = {'subs': {s: {'retained': ret}}}
        try:
            ok = consol_assoc._init_retained(P, x)
        finally:
            P.st = st0
        if ok:
            consol_assoc._one(P, x, None)
            P.checks.append((f'{s} 지배력 상실 연도 잔여지분 지분법: 상실일 {c["disp"].isoformat()} 이후 기말까지(관계기업 시트 행). 관계기업 시트 기타포괄손익 '
                             '누계 칸은 상실일 이후 변동, 배당 시트의 상실일 전 종속기업 배당이 수취 배당으로 잡히지 않았는지 검토', loc['t_r'], 'REVIEW'))


def _prime_retained(P):
    """지배력 상실 연도에 지분법을 시작한 잔여지분: 다음 연도(이월 JSON 실행)에는 관계기업 이월 상태가 있어 consol_assoc.period 가
    시작 정보(지분율·계정·시작 금액)를 다시 읽지 않으므로 호출 전에 이월 retained 로 채운다. 같은 실행 안 연속 연도는 이미 채워져 있다."""
    m = P.m
    sa = (P.st or {}).get('assoc') or {}
    for a, x in (getattr(m, 'assoc', None) or {}).items():
        if x.get('from_ret') and x.get('share') is None and a in sa and m.co[a]['disp'] and m.co[a]['disp'] < P.F:
            consol_assoc._init_retained(P, x)


# ------------------------------------------------------------------ 개시 (전기 이월)
def carried_lines(P, s, carry):
    m = P.m
    for e in carry:
        P.add(s, '개시', e['kind'], f'개시: {e["memo"]}', e['acct'], e['amt'], '전기말 연결조정 이월', tag=_tag(P, '개시'),
              **({'nci': 'OPEN'} if e['acct'] == m.A['NCI'] else {}))


def make_carry(m, P, s):
    """기준일(회계연도말) 조정분개 중 블록 s 를 다음 연도 개시분개로 접는다: 손익 -> 이익잉여금, 채권채무·수익비용 상계 제외.

    처분된 종속회사는 다음 연도에 회사 열이 없으므로 회사 열과 조정을 합친 순액을 이월한다.
    자산·부채·손익은 0 또는 이익잉여금으로 접고, 이익잉여금 밖의 자본 계정(자본잉여금, OCI 누계 등)은 계정별로 남긴다."""
    if 'disp' in P.info.get(s, {}):
        RE = m.A['RE']
        comp = {}
        for a, v in P.tr[s]['krw'].items():
            if a in m.acc and m.acc[a]['type'] in EQUITY and a != RE:
                comp[a] = comp.get(a, 0) + v
        for e in P.E:
            if e['blk'] != s or e['kind'] in ('내부거래', consol_eqm.KIND, consol_assoc.KIND, NET_KIND) + consol_structure.NO_CARRY + consol_ict.KINDS + consol_acq.NO_CARRY:
                continue
            a = e['acct']
            if a in m.acc and m.acc[a]['type'] in EQUITY and a != RE:
                comp[a] = comp.get(a, 0) + e['amt']
        out = [dict(kind='처분', acct=a, amt=v, memo='처분 종속기업 자본 구성 이월') for a, v in comp.items() if v]
        # 처분 블록이 남긴 미실현 조정(연결실체에 남는 매입회사 보유 자산, unrealized_kept)은 종류·계정 그대로 이월
        kept = P.info[s]['disp'].get('keep') or []
        out += [dict(kind=kind, acct=a, amt=v, memo='처분 종속기업 판매 내부거래 미실현이익(연결실체 보유 자산)') for kind, a, v in kept if v]
        # 지배력 상실 잔여지분(지분변동 시트 지배력상실 행): 연결 계정 시작 금액과 지배기업 장부 잔여지분 대체를 그대로 이월
        loc = P.info[s]['disp'].get('loc') or {}
        ret = [(loc['acct_con'], loc['t_r']), (loc['acct_sep'], -loc['b_r'])] if loc.get('r') else []
        out += [dict(kind=consol_events.LOSS_KIND, acct=a, amt=v, memo='지배력 상실 잔여지분(연결 시작 금액, 지배기업 장부 대체)')
                for a, v in ret if v]
        re_v = -sum(v for v in comp.values()) - sum(v for _, _, v in kept) - sum(v for _, v in ret)
        if re_v:
            out.append(dict(kind='처분', acct=RE, amt=re_v, memo='처분 종속기업 누적손익'))
        return out
    agg = {}
    disposed = False
    for e in P.E:
        if e['blk'] != s or e['kind'] in ('내부거래', consol_eqm.KIND, consol_assoc.KIND, NET_KIND) + consol_structure.NO_CARRY + consol_ict.KINDS + consol_acq.NO_CARRY:
            continue
        a = e['acct']
        if a in m.acc and m.acc[a]['type'] in PL:
            a = m.A['RE']
        if disposed:
            a = m.A['RE']
        key = ('처분' if disposed else e['kind'], a)
        agg[key] = agg.get(key, 0) + e['amt']
    # 처분된 종속회사는 회사 열과 조정이 모두 이익잉여금으로 접혀 순액 0 이 된다 (원가법 지배기업 기준)
    names = {'투자자본상계': '취득시점 투자자본상계', 'PPA상각': 'PPA 상각 누계', '환산': '영업권·FV차액 환산차이 누계', '비지배지분': '비지배지분 누계',
             '배당': '종속기업 배당 누계', '미실현재고': '재고 미실현이익', '미실현유형자산': '유형자산 미실현이익 누계',
             '외부차이이연법인세': '투자 일시적차이 이연법인세', '처분': '처분 종속기업 누적손익', '수기조정': '수기조정 누계', RECL_KIND: '자본 내부 대체 누계', SEP_IMP_KIND: '별도 손상 되돌림 누계',
             '영업권상각': '영업권 상각 누계', IMP_KIND: '영업권 손상차손 누계', consol_events.KIND: '지배력 유지 지분변동 누계',
             consol_events.STEP_KIND: '단계취득 이전 보유지분 재측정·지분법 누계',
             consol_structure.FXH_KIND: '보유회사 투자주식 환산차이 환원 누계', consol_structure.SIM_KIND: '상호보유 전통법 귀속 누계',
             consol_acq.KIND_AC: '취득관련원가 누계', consol_acq.KIND_MP: '측정기간 조정 재작성'}
    out = []
    for (kind, a), v in agg.items():
        if v:
            out.append(dict(kind=kind, acct=a, amt=v, memo=names.get(kind, kind)))
    return out


# ------------------------------------------------------------------ 기간 실행
def open_equity_of(P, s):
    """종속회사의 기초(마감후) 또는 취득일 자본: fc / hist / cta / rate."""
    m = P.m
    c = m.co[s]
    if c['acq'] >= P.F:
        hist = {a: r0(v * c['acq_rate']) for a, v in m.acq_eq[s].items()}
        return dict(fc=dict(m.acq_eq[s]), hist=hist, cta=0, rate=c['acq_rate'], src='취득일')
    st = P.st
    if st and s in st['subs']:
        x = st['subs'][s]
        return dict(fc=dict(x['eq_fc']), hist=dict(x['eq_hist']), cta=x['cta'], rate=x['rate'], src='이월')
    return None


def founded(c):
    """회사 시트 비고에 '설립'(설립 출자)이 있고 '인수'가 없으면 설립형 종속기업. 영업권·공정가치 차액 없이 출자금과 설립 시 자본을 상계한다."""
    memo = c.get('memo') or ''
    return '설립' in memo and '인수' not in memo


def _recon_fx(P, s, eq_fc, acq_h, ra):
    """재구성 개시 자본의 역사적 원화와 기초환율. 해외 종속기업은 자본 환율 이력(consol_fx.hist_of)이 있으면 그 환율로,
    없으면 취득 후 변동을 기초환율로 환산한다(근사, 개시 확인 항목). 반환 (기초환율, 역사적 원화, 기록)."""
    m = P.m
    c = m.co[s]
    if not c['foreign']:
        hist = {a: acq_h.get(a, 0) + r0(v - m.acq_eq[s].get(a, 0)) for a, v in eq_fc.items()}
        return 1.0, hist, dict(ro_src='국내')
    H = consol_fx.hist_of(m, s)
    ro = H['open'] or ra
    rec = dict(ro_src='이력' if H['open'] else '평균 근사', ro=ro, approx={}, by_hist={})
    hist = {}
    for a, v in eq_fc.items():
        rows = H['rows'].get(a, [])
        used = sum(x for x, _, _ in rows)
        h_rows = sum(r0(x * r) for x, r, _ in rows)
        rest = v - m.acq_eq[s].get(a, 0) - used
        hist[a] = acq_h.get(a, 0) + h_rows + r0(rest * ro)
        if rows:
            rec['by_hist'][a] = dict(fc=used, krw=h_rows, n=len(rows))
        if abs(rest) > 1e-6:
            rec['approx'][a] = dict(fc=rest, krw=r0(rest * ro), with_hist=bool(rows))
    return ro, hist, rec


def _early_events(m, s, F):
    return [e for e in (getattr(m, 'events', None) or {}).get(s, []) if e['date'] < F]


def recon_events_ok(m, s, F):
    """이월 자료 없이 첫 기간 전 지분변동 이벤트를 재구성할 수 있는지. (가능 여부, 사유)."""
    evs = _early_events(m, s, F)
    if not evs:
        return True, ''
    c = m.co[s]
    # 소유관계 시트가 있어도 지배기업 단독 직접 보유이고 다른 회사 주식을 갖지 않는 종속기업(consol_structure direct)은 행렬과 독립
    deep = consol_structure.active(m) and s not in ((getattr(m, 'st', None) or {}).get('direct') or ())
    if deep or consol_pref.active(m, s) or (getattr(m, 'steps', None) or {}).get(s):
        return False, '다단계 지배구조, 우선주, 단계취득이 있는 종속기업의 첫 기간 전 지분변동은 재구성 범위 밖'
    if c['foreign']:
        miss = [e['date'].isoformat() for e in evs if not e['rate']]
        if miss:
            return False, (f'해외 종속기업의 첫 기간 전 지분변동({", ".join(miss)}) 이벤트일 환율이 없어 재구성 범위 밖. '
                           '지분변동 시트 이벤트일 환율 칸을 채우시거나 이월 자료를 주십시오')
        if (m.ppa.get(s) if isinstance(getattr(m, 'ppa', None), dict) else None):
            return False, '공정가치 차액(PPA)이 있는 해외 종속기업의 첫 기간 전 지분변동은 재구성 범위 밖'
    if consol_policy.gw_amort_months(m.policy, s) and any(e['type'] in ('BUY', 'SELL') for e in evs):
        return False, '영업권을 상각하는 종속기업의 첫 기간 전 추가취득·일부처분은 재구성 범위 밖'
    return True, ''


def _hist_date(label):
    """자본 환율 이력 행의 연도 또는 일자 칸을 날짜로. 일자(yyyy-mm-dd)는 그날, 연도만 있으면 그해 말일(마지막 4자리 연도). 못 읽으면 None."""
    import re
    t = s_(label)
    mm = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', t)
    if mm:
        try:
            return dt.date(int(mm.group(1)), int(mm.group(2)), int(mm.group(3)))
        except ValueError:
            return None
    ys = re.findall(r'(?<!\d)(\d{4})(?!\d)', t)
    return dt.date(int(ys[-1]), 12, 31) if ys else None


def _recon_fx_split(P, sub, s, early, delta):
    """해외 종속기업 첫 기간 전 지분변동 구간 나눔 재료. 자본 환율 이력(consol_fx.hist_of)이 이익잉여금·OCI 변동을 기능통화로 모두 설명하고
    행마다 연도(일자)를 읽을 수 있으면 이벤트 전후를 이력으로 나눈다(seg = 구간별 원화 증가, w = 이벤트 전 기능통화 비율).
    아니면 seg None(원화 변동을 구간 비율로 비례 배분)."""
    m = P.m
    H = consol_fx.hist_of(m, s)
    n = len(early)
    out = dict(seg=None, w=[None] * n, cum=None, cum_a=None)
    if not delta:
        return out
    rows = {}
    for a, d in delta.items():
        rs = H['rows'].get(a, [])
        if abs(sum(x for x, _, _ in rs) - d) > 0.5:
            return out
        rows[a] = []
        for x, r, lab in rs:
            t = _hist_date(lab)
            if t is None:
                return out
            rows[a].append((t, x, r0(x * r)))
    seg = [dict() for _ in range(n + 1)]
    bounds = [e['date'] for e in early]
    for a, rs in rows.items():
        for t, x, k in rs:
            i = next((j for j, b in enumerate(bounds) if t <= b), n)
            seg[i][a] = seg[i].get(a, 0) + k
    d_fc = sum(delta.values())
    cum, cum_a, w = [], [], []
    for j, b in enumerate(bounds):
        ca = {a: sum(k for t, _, k in rs if t <= b) for a, rs in rows.items()}
        cum_a.append(ca)
        cum.append(sum(ca.values()))
        fc_b = sum(x for rs in rows.values() for t, x, _ in rs if t <= b)
        w.append(fc_b / d_fc if abs(d_fc) > 1e-9 else None)
    out.update(seg=seg, w=w, cum=cum, cum_a=cum_a)
    return out


def _recon_segments(P, sub, s, early, eq_fc):
    """첫 기간 전 지분변동 이벤트가 있는 국내 종속기업 재구성: 취득일부터 이벤트일로 나눈 구간마다 공정가치 차액·영업권 상각과
    순손익 비지배 몫을 그 구간 지분율로 배분하고, 이벤트마다 지배력 유지 지분변동(자본거래)을 consol_events.post 와 같은 식으로 개시분개에 넣는다.
    구간 손익 = 취득일부터 기초까지 자본(이익잉여금·기타포괄손익누계) 누적 변동 x 구간 비율. 구간 비율은 이벤트일까지 손익 비율 칸(공란 = 일할).
    반환 (상각 합계, 세효과 합계)."""
    m = P.m
    c = m.co[s]
    L = sub.led[s]
    F = P.F
    acq = c['acq']
    fx = bool(c['foreign'])
    N = max((F - acq).days, 1)
    acq_eq = m.acq_eq[s]
    keys = dict.fromkeys(list(eq_fc) + list(acq_eq))
    delta = {a: eq_fc.get(a, 0) - acq_eq.get(a, 0) for a in keys if m.acc[a]['type'] in ('자본-이익잉여금', '자본-OCI누계')
             and not (fx and a == m.A['CTA'])}
    fxs = _recon_fx_split(P, sub, s, early, delta) if fx else None
    W = []
    for j, e in enumerate(early):
        if e['w'] is not None:
            w = e['w']
        elif fxs and fxs['w'][j] is not None:
            w = fxs['w'][j]          # 자본 환율 이력의 연도별 증감으로 이벤트 전 몫을 잰다
        else:
            w = max(0, (e['date'] - acq).days) / N
        W.append(w)
    for i in range(1, len(W)):
        W[i] = max(W[i], W[i - 1])
    W = [0.0] + W + [1.0]
    bounds = [acq] + [e['date'] for e in early] + [F]
    capd = {a: eq_fc.get(a, 0) - acq_eq.get(a, 0) for a in keys if m.acc[a]['type'] == '자본-기타' and eq_fc.get(a, 0) - acq_eq.get(a, 0)}
    if fx:
        # 해외: 제거·배분 금액은 원화(역사적 환율). 자본 계정 변동은 이력 원화, 이익잉여금·OCI 변동은 이력 원화를 구간 비율로 나눈다
        T = sub.tr[s]
        H = T['eq_hist']
        acq_h = sub.info[s]['open']['hist']
        capd_k = {a: H.get(a, 0) - acq_h.get(a, 0) for a in capd}
        delta_k = {a: H.get(a, 0) - acq_h.get(a, 0) for a in delta}
        cta_tot = T['cta']
        h0 = sum(acq_h.values())
        cta_prev = 0
    ktot = sum(e['K_fc'] for e in early if e['type'] in consol_events.CAPITAL)
    if abs(-sum(capd.values()) - ktot) > max(m.tol, 1) + len(capd):
        m.errors.append(f'{s}: 첫 기간 전 지분변동 자본 변동 합계 {ktot:,.0f} 과 취득일부터 기초까지 자본-기타 계정 변동 {-sum(capd.values()):,.0f} 불일치')
    na0 = -sum(acq_eq.values())
    d_tot = -sum(delta.values())
    accts = consol_policy.eqtx_accounts(m.policy)
    names = [a for a, _ in accts]
    for a, disc in accts:
        m.ensure(a, '자본-기타', disc)
    bal = P.recon_eqtx = getattr(P, 'recon_eqtx', None) or {a: 0 for a in names}
    last_cap = [e for e in early if e['type'] in consol_events.CAPITAL]
    last_cap = last_cap[-1] if last_cap else None
    inv_book = c['cons']
    cum_k = 0
    amort_tot = tax_tot = 0
    rows = []
    tag = _tag(P, '개시')
    rr = sub.tr[s]['ra'] if fx else 1.0
    cum_kk = 0
    for i in range(len(bounds) - 1):
        sub.F = bounds[i]
        end_i = bounds[i + 1] - ONE
        a_i = t_i = 0
        if end_i >= bounds[i]:
            a_i, t_i = ppa_amort(sub, s, end_i, sec='개시', ra=rr)
            gw_amort(sub, s, end_i, sec='개시', ra=rr)
        if i == len(early) and tax_at(m, s, -1, 'ppa') is not None:
            # 첫 기간 전 세율 변동은 마지막 지분변동 뒤(첫 기간 직전)에 잰다
            dt_ = ppa_tax_change(sub, s, -1, sec='개시', ra=1.0)
            t_i += dt_
            if dt_:
                m.assumptions.append(('PPA 이연법인세', s, '첫 기간 전 세율 변동을 마지막 지분변동 이후로 보고 재구성', dt_))
        amort_tot += a_i
        tax_tot += t_i
        n = c['nci']
        f = W[i + 1] - W[i]
        x = r0(n * (-a_i + t_i))
        if x:
            memo = f'{c["name"]} 공정가치 차액 상각 중 비지배 몫 {n:.2%}({bounds[i].isoformat()}부터)'
            sub.add(s, '개시', '비지배지분', memo, m.A['RE'], x, '', tag=tag)
            sub.add(s, '개시', '비지배지분', memo, m.A['NCI'], -x, '', tag=tag, nci='NI')
        for a, d in sorted(delta.items()):
            y = r0(n * f * (delta_k[a] if fx and fxs['seg'] is None else d))
            if fx and fxs['seg'] is not None:
                y = r0(n * fxs['seg'][i].get(a, 0))
            if y:
                memo = f'{c["name"]} 자본 변동({a}) 중 비지배 몫 {n:.2%}({bounds[i].isoformat()}부터, 비율 {f:.4f})'
                sub.add(s, '개시', '비지배지분', memo, a, -y, '', tag=tag)
                sub.add(s, '개시', '비지배지분', memo, m.A['NCI'], y, '', tag=tag, nci='OCI' if m.acc[a]['type'] == '자본-OCI누계' else 'RE')
        if fx:
            # 구간 환산차이(누계 환산차이의 구간 증가분) 중 비지배 몫. 이벤트일 누계 = 이벤트일 순자산 x 이벤트일 환율 - 이벤트 전 역사적 원화
            if i < len(early):
                e_ = early[i]
                na_fc_e = na0 + W[i + 1] * d_tot + cum_k
                h_e = h0 + (fxs['cum'][i] if fxs['seg'] is not None else W[i + 1] * sum(delta_k.values())) + cum_kk
                cta_i = -(na_fc_e * e_['rate']) - h_e
            else:
                cta_i = cta_tot
            y = r0(n * (cta_i - cta_prev))
            if y:
                memo = f'{c["name"]} 해외사업환산차이 중 비지배 몫 {n:.2%}({bounds[i].isoformat()}부터)'
                sub.add(s, '개시', '비지배지분', memo, m.A['CTA'], -y, '', tag=tag, oci='SUB')
                sub.add(s, '개시', '비지배지분', memo, m.A['NCI'], y, '', tag=tag, nci='OCI')
            cta_prev = cta_i
        if i >= len(early):
            break
        e = early[i]
        p0, p1 = e['p0'], e['p1']
        n0, n1 = 1 - p0, 1 - p1
        fvd_net = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
        na_e = na0 + W[i + 1] * d_tot + cum_k + fvd_net
        K = e['K_fc'] if e['type'] in consol_events.CAPITAL else 0
        K_fc = K
        if fx:
            na_e = (na0 + W[i + 1] * d_tot + cum_k) * e['rate'] + fvd_net
            K = r0(K_fc * e['rate'])
        d_nci = r0(n1 * (na_e + K) - n0 * na_e)
        cash_p = consol_events.CASH_SIGN[e['type']] * e['C']
        if e['dinv'] is not None:
            dinv = e['dinv']
        elif e['type'] == 'SELL' and e.get('gain_in') is not None:
            dinv = r0(e['gain_in'] - cash_p)
        elif e['type'] == 'SELL':
            dinv = -r0(inv_book * (p0 - p1) / p0)
        else:
            dinv = -cash_p
        gain = r0(cash_p + dinv)
        memo = f'{c["name"]} 지분변동 {consol_events.TYPE_NAME[e["type"]]}({e["date"].isoformat()}) 지분율 {p0:.2%}에서 {p1:.2%}로'
        lines = []
        if e is last_cap:
            for a, v in (capd_k if fx else capd).items():
                lines.append((a, -v, '종속기업 자본 변동 제거', {}))
        if dinv:
            lines.append((c['inv_acct'], -r0(dinv), '지배기업 장부 투자주식 변동 제거', {}))
        if gain:
            lines.append((m.A['RE'], gain, '지배기업 장부 처분손익 제거(연결은 자본거래)', {}))
        lines.append((m.A['NCI'], -d_nci, f'비지배지분 조정 = {n1:.2%} x (이벤트일 순자산 {na_e:,.0f} + 자본변동 {K:,.0f}) - {n0:.2%} x 이벤트일 순자산'
                      + (f'(이벤트일 환율 {e["rate"]:,.4f})' if fx else ''), dict(nci='EQTX')))
        for a, d in sorted(delta.items()):
            if m.acc[a]['type'] != '자본-OCI누계':
                continue
            if fx:
                d_e = fxs['cum_a'][i].get(a, 0) if fxs['seg'] is not None else W[i + 1] * delta_k[a]
            else:
                d_e = W[i + 1] * d
            val = r0((p1 - p0) * d_e)
            if val:
                lines.append((a, val, '기타포괄손익누계 지배 몫 재귀속', dict(oci='EQTX')))
        if fx:
            val = r0((p1 - p0) * cta_prev)
            if val:
                lines.append((m.A['CTA'], val, '해외사업환산차이 누계 지배 몫 재귀속(이벤트일)', dict(oci='EQTX')))
        if e['type'] == 'ISSUE' and abs(p0 - p1) < 1e-9 and abs(-cash_p - p1 * K) > max(m.tol, 1):
            P.checks.append((f'{s} 첫 기간 전 유상증자({e["date"].isoformat()}): 지배기업 납입액 {-cash_p:,.0f} 이 지분율 x 순자산 증가 {p1 * K:,.0f} 과 다름. '
                             '차이를 자본거래 차액으로 두었음(신주발행비라면 이익잉여금, 검토)', -cash_p - p1 * K, 'REVIEW'))
        for a, v, subm, kw in lines:
            sub.add(s, '개시', consol_events.KIND, memo, a, v, subm, tag=tag, **kw)
        plug = -sum(v for _, v, _, _ in lines)
        amt = -plug
        split = {}
        if len(names) == 1 or amt >= 0:
            split[names[0]] = amt
        else:
            use = min(-amt, max(bal[names[0]], 0))
            if use:
                split[names[0]] = -use
            if -amt - use:
                split[names[1]] = -(-amt - use)
        for a, v in split.items():
            bal[a] += v
            sub.add(s, '개시', consol_events.KIND, memo, a, -v, '자본거래 차액(지배 귀속)', tag=tag, eqtx='CAP')
        rows.append(dict(date=e['date'].isoformat(), type=consol_events.TYPE_NAME[e['type']], p0=p0, p1=p1, w=W[i + 1],
                         w_src='입력' if e['w'] is not None else ('자본 환율 이력' if fx and fxs['w'][i] is not None else '일할'),
                         na_e=round(na_e), K=K, d_nci=d_nci, dinv=dinv, gain=gain, cap=plug)
                    | (dict(rate=e['rate'], cta_e=round(cta_prev), split='이력' if fxs['seg'] is not None else '비례') if fx else {}))
        if dinv:
            L['ev_inv'] = L.get('ev_inv', 0) + dinv
            inv_book += dinv
        cum_k += K_fc
        if fx:
            cum_kk += -K          # 역사적 원화(대변 -) 누계에 이벤트 자본 변동을 더한다
        consol_events._use(c, p1)
    sub.F = acq
    return amort_tot, tax_tot, rows


def reconstruct(P, s):
    """전기 이월 자료가 없을 때 취득일부터 기초까지 누적 조정을 재구성한다 (가정, 재요청).

    해외 종속기업 자본은 자본 환율 이력(05_환율 자본환율 시트)이 있으면 그 환율로, 없으면 기초환율로 환산한다.
    첫 기간 전 지분변동(국내, recon_events_ok)은 이벤트일로 나눈 구간별로 재구성한다(_recon_segments).
    재구성에 쓴 가정은 P.recon[s] 에 모아 결과 open_chk(개시 확인 표)로 낸다."""
    m = P.m
    c = m.co[s]
    k = P.k
    m.assumptions.append(('개시분개', s, '04_전기연결 이월 자료 없음, 취득일부터 기초까지 재구성. 해외는 취득 후 변동을 평균환율로 가정', '-'))
    m.requests.append((f'{s} 전기말 연결조정 이월 자료(연결이월 JSON 또는 전기 연결정산표)', '첫 기준일 이전 취득'))
    ra = m.rate(s, k, 'avg')
    div_krw = consol_structure.div_total(m, k, s)
    div_fc = div_krw / ra if c['foreign'] and ra else div_krw
    if P.m.disposed_at.get((s, k)):
        m.errors.append(f'{s}: 첫 기준일에 처분되었고 전기 이월 자료도 없어 기초 자본을 알 수 없음 (04_전기연결 필요)')
        eq_fc = dict(m.acq_eq[s])
    else:
        eq_fc = {a: v for a, v in m.bal[s][k].items() if m.acc[a]['type'] in EQUITY}
        # 기초 이익잉여금 = 기준일 마감전 이익잉여금 + 당기 배당. 부호 금액(대변 -)에서 배당은 차변(+)이므로 빼야 기초가 된다.
        # (종전 + div_fc 는 기초 이익잉여금을 배당의 두 배만큼 낮게 잡아 개시 비지배 몫과 당기 이익잉여금 직접 변동 몫이 같은 금액 반대로 생겼다)
        eq_fc[m.A['RE']] = eq_fc.get(m.A['RE'], 0) - div_fc
        _open_equity_input(P, s, eq_fc)
        _open_less_current_capital(P, s, eq_fc)
    acq_h = {a: r0(v * c['acq_rate']) for a, v in m.acq_eq[s].items()}
    ro, hist, fxrec = _recon_fx(P, s, eq_fc, acq_h, ra)
    if c['foreign']:
        _reprice_early_capital(P, s, hist, fxrec)
    na_krw = r0(-sum(eq_fc.values()) * ro)
    cta = -(na_krw + sum(hist.values())) if c['foreign'] else 0
    open_eq = dict(fc=eq_fc, hist=hist, cta=cta, rate=ro, src='재구성')
    early = _early_events(m, s, P.F)
    ok, why = recon_events_ok(m, s, P.F)
    rec = dict(fx=fxrec, cta=cta, founded=founded(c), early=len(early), ev_ok=ok, ev_why=why,
               open_less=(getattr(P, 'open_less', None) or {}).get(s) or {})
    if not hasattr(P, 'recon'):
        P.recon = {}
    P.recon[s] = rec
    if early and not ok:
        m.errors.append(f'{s}: 기준일{k + 1} 이전 지분변동 이벤트가 있는데 전기 이월 자료가 없음. {why}(04_전기연결 필요)')
    # 가상 기간: 취득일 ~ 기초 전일, 당기분을 개시로 기록
    sub = Period(m, k, None)
    sub.F = c['acq']
    sub.d = P.F - ONE
    sub.fy = P.fy
    sub.led[s] = new_ledger(m, s)
    sub.info[s] = dict(open=dict(fc=dict(m.acq_eq[s]), hist=acq_h, cta=0, rate=c['acq_rate']))
    sub.tr[s] = dict(krw={}, eq_hist=hist, cta=cta, cta_open=0, ra=ro, ni=0)
    p_open = c['share']
    seg = bool(early) and ok
    if seg:
        consol_events._use(c, c.get('share_acq', c['share']))   # 취득일 지분율로 상계, 구간마다 이벤트 지분율
    acquisition(sub, s, sec='개시')
    aq = sub.info[s].get('acq')
    rec['gw'] = (aq or {}).get('gw', 0)
    if aq and sub.led[s].get('y0') is None and consol_structure.active(m):
        # 다단계 V07·V24 원천: 취득일 조정 순자산 Y0(재구성 취득 금액). 이월 JSON 이 없어도 None 으로 남기지 않는다
        sub.led[s]['y0'] = r0(aq.get('fv_net_fc', 0) * aq.get('rate', c['acq_rate']))
    if 'step' in sub.info[s]:
        P.info[s]['step'] = sub.info[s]['step']
    if seg:
        amort, tax, rec['events'] = _recon_segments(P, sub, s, early, eq_fc)
        consol_events._use(c, p_open)
    else:
        amort, tax = ppa_amort(sub, s, P.F - ONE, sec='개시', ra=ro)
        tax += ppa_tax_change(sub, s, -1, sec='개시', ra=ro)
        gw_amort(sub, s, P.F - ONE, sec='개시', ra=ro)
    gw_impairment_open(P, sub, s, ro)
    fx_gw_fvd(sub, s, ro, sec='개시')
    equity_reclass(sub, s, recon=True)
    if seg and sub.info[s].get('recl'):
        m.errors.append(f'{s}: 첫 기간 전 지분변동과 자본 내부 대체(무상증자·결손보전 등)가 함께 있어 재구성 범위 밖(04_전기연결 필요)')
    if not seg:
        nci_current(sub, s, -amort + tax, sec='개시', re_delta=True)
    rec['gw_amort'] = -sum(e['amt'] for e in sub.E if e['kind'] == '영업권상각' and e['acct'] == m.A['GW'])
    rec['gw_am_m'] = sub.led[s].get('gw_am_m')
    rec['ppa_amort'] = amort
    P.checks.extend(x for x in sub.checks if x[0].startswith((f'{s} 우선주', f'{s} 자본-기타 계정 변동', f'{s} 자본 내부 대체', f'{s} 설립'))
                    and not (seg and x[0].startswith(f'{s} 자본-기타 계정 변동')))      # 첫 기간 전 지분변동 구간이 이미 처리(불일치면 위에서 중단)
    for e in sub.E:
        a = e['acct']
        if a in m.acc and m.acc[a]['type'] in PL:
            e['acct'] = m.A['RE']
        e['sec'] = '개시'
        e['tag'] = _tag(P, '개시')
        e['memo'] = '개시(재구성): ' + e['memo']
        if e['acct'] == m.A['NCI']:
            e['nci'] = 'OPEN'
        e.pop('dtside', None)
        P.E.append(e)
    P.led[s] = sub.led[s]
    if c['ob'] and 'ob_open' in c:
        _ob_open(P, s, eq_fc)
    return open_eq


def _open_less_current_capital(P, s, eq_fc):
    """재구성 개시 자본은 기준일 잔액에서 출발한다. 첫 기간 안에 유상증자·감자·자기주식 이벤트가 있고 자본-기타 계정의 첫 기간 기초 금액
    (취득시 자본 5번째 칸)이 없으면 기준일 잔액에 이미 들어 있는 당기 자본 변동을 빼서 기초로 둔다. 바뀐 자본-기타 계정이 하나일 때만
    자동으로 빼고, 여럿이면 기초 금액 입력을 요청한다."""
    m = P.m
    evs = [e for e in (getattr(m, 'events', None) or {}).get(s, []) if P.F <= e['date'] <= P.d and e['type'] in consol_events.CAPITAL]
    if not evs:
        return
    given = m.open_eq_in.get(s) or {}
    capa = [a for a in eq_fc if m.acc[a]['type'] == '자본-기타']
    if any(a in given for a in capa):
        return
    k_fc = sum(e['K_fc'] for e in evs)
    acq_eq = m.acq_eq[s]
    moved = [a for a in capa if abs(eq_fc.get(a, 0) - acq_eq.get(a, 0)) >= 0.5]
    if len(moved) != 1:
        m.errors.append(f'{s}: 첫 기간 안에 자본 변동 이벤트가 있고 이월 자료가 없는데 자본-기타 계정 {len(moved)}개가 바뀌어 기초 금액을 나눌 수 없음. '
                        '취득시 자본 시트 첫 기간 기초 금액 칸에 자본 계정별 기초 금액을 넣어 주십시오')
        return
    a = moved[0]
    eq_fc[a] = eq_fc.get(a, 0) + k_fc          # 대변(-) 잔액에 증가분 k_fc 를 되돌린다
    P.open_less = getattr(P, 'open_less', None) or {}
    P.open_less[s] = {a: k_fc}
    m.assumptions.append(('기초 자본', s, f'{a} 첫 기간 기초 = 기준일 잔액 - 당기 자본 변동 이벤트 합계(기능통화)', k_fc))
    P.checks.append((f'{s} {a} 첫 기간 기초 금액이 없어 기준일 잔액에서 당기 자본 변동 이벤트 {k_fc:,.2f}(기능통화)를 빼 기초로 두었습니다. '
                     '전기말 금액이 다르면 취득시 자본 시트 첫 기간 기초 금액 칸에 넣어 주십시오', k_fc, 'REVIEW'))


def _reprice_early_capital(P, s, hist, fxrec):
    """해외 종속기업 첫 기간 전 자본 변동 이벤트(증자 등)의 자본-기타 계정 원화를 이벤트일 환율로 다시 잰다. 자본 환율 이력에 그 계정 행이 없어
    기초환율로 근사한 기능통화 금액(fxrec approx)이 첫 기간 전 이벤트 순자산 변동 합계와 같을 때만 바꾼다."""
    m = P.m
    early = [e for e in _early_events(m, s, P.F) if e['type'] in consol_events.CAPITAL]
    if not early or not all(e['rate'] for e in early):
        return
    ap = {a: x for a, x in (fxrec.get('approx') or {}).items() if m.acc[a]['type'] == '자본-기타' and not x.get('with_hist')}
    if len(ap) != 1:
        return
    a, x = next(iter(ap.items()))
    k_fc = sum(e['K_fc'] for e in early)
    if abs(-x['fc'] - k_fc) > 0.5:
        return
    k_krw = sum(r0(e['K_fc'] * e['rate']) for e in early)
    hist[a] += -k_krw - x['krw']
    fxrec.setdefault('event_rate', {})[a] = dict(fc=-k_fc, krw=-k_krw)
    x['krw'] = -k_krw
    x['event_rate'] = True


def _open_equity_input(P, s, eq_fc):
    """취득시 자본 시트의 첫 기간 기초 금액(전기말 마감후)으로 재구성 개시 자본을 바꾼다. 공란인 기타포괄손익누계는 종전대로 기말 금액을 기초로 보고
    가정 행과 REVIEW 로 알린다."""
    m = P.m
    given = m.open_eq_in.get(s) or {}
    eq_fc.update(given)
    blank = {a: -v for a, v in eq_fc.items() if m.acc[a]['type'] == '자본-OCI누계' and a not in given and abs(v) >= 0.5
             and not (a == m.A['CTA'] and m.co[s]['foreign'])}
    if blank:
        tot = sum(blank.values())
        m.assumptions.append(('기초 기타포괄손익누계', s, f'첫 기간 기초 금액 미입력({", ".join(blank)}), 기말 금액을 기초로 가정(당기 변동 0)', tot))
        P.checks.append((f'{s} 기타포괄손익누계({", ".join(blank)}) 기초 금액 자료가 없어 기말 금액 {tot:,.0f} 을 기초로 두었습니다. 당기 기타포괄손익 변동이 0 으로 '
                         '나옵니다. 전기말 금액을 취득시 자본 시트 첫 기간 기초 금액 칸에 넣어 주십시오', tot, 'REVIEW'))


def _ob_open(P, s, eq_fc):
    """회사 시트 투자 이연법인세 기초 잔액(부채 +)의 재구성 개시분개. 기타포괄손익 인식분은 그 종속기업 기타포괄손익누계 계정, 나머지는 이익잉여금."""
    m = P.m
    c = m.co[s]
    v, q = r0(c['ob_open']), r0(c['ob_open_oci'])
    memo = f'{c["name"]} 투자 일시적차이 이연법인세 전기말 잔액(입력값)'
    kw = dict(tag=_tag(P, '개시'))
    P.add(s, '개시', '외부차이이연법인세', memo, m.A['DTL'], -v, '', **kw)
    if q:
        if c['foreign']:
            parts = [(m.A['CTA'], q)]
        else:
            o = {a: -(x - m.acq_eq[s].get(a, 0)) for a, x in eq_fc.items() if m.acc[a]['type'] == '자본-OCI누계'}
            o = {a: x for a, x in o.items() if abs(x) >= 0.5}
            tot = sum(o.values())
            if not o or abs(tot) < 0.5:
                m.errors.append(f'회사 {s}: 투자 이연법인세 기초 잔액 중 기타포괄손익 인식분을 둘 기타포괄손익누계 계정 기초 잔액이 없음')
                return
            parts = [(a, r0(q * x / tot)) for a, x in o.items()]
            parts[-1] = (parts[-1][0], q - sum(x for _, x in parts[:-1]))
        for a, x in parts:
            P.add(s, '개시', '외부차이이연법인세', memo, a, x, '기타포괄손익 인식분', **kw)
    P.add(s, '개시', '외부차이이연법인세', memo, m.A['RE'], v - q, '', **kw)
    P.led[s]['ob_book'] = -v


def _virtual(P, s, ppa_list, end):
    """PPA 목록(잠정 또는 확정)으로 취득일부터 end 까지 가상 기간(reconstruct 와 같은 절차, 국내 종속기업)을 돌린다."""
    m = P.m
    c = m.co[s]
    keep = m.ppa[s]
    m.ppa[s] = ppa_list
    try:
        sub = Period(m, P.k, None)
        sub.F = c['acq']
        sub.d = end or c['acq']
        sub.fy = P.fy
        sub.led[s] = new_ledger(m, s)
        acq_h = {a: r0(v * c['acq_rate']) for a, v in m.acq_eq[s].items()}
        sub.info[s] = dict(open=dict(fc=dict(m.acq_eq[s]), hist=acq_h, cta=0, rate=c['acq_rate']))
        sub.tr[s] = dict(krw={}, eq_hist=acq_h, cta=0, cta_open=0, ra=1.0, ni=0)
        acquisition(sub, s, sec='개시')
        if end is not None and end >= c['acq']:
            amort, tax = ppa_amort(sub, s, end, sec='개시', ra=1.0)
            gw_amort(sub, s, end, sec='개시', ra=1.0)
            nci_current(sub, s, -amort + tax, sec='개시', re_delta=True)
    finally:
        m.ppa[s] = keep
    return sub


MPA_FIELDS = ('fvd_book', 'acc_book', 'cum_m', 'cum_fc', 'dtl_book', 'gw_fc', 'gw_book', 'bargain', 'acq_nci', 'gw_am_m', 'gw_am_fc')


def _mpa(P, s, oe):
    """측정기간 조정(consol_acq): PPA 시트는 확정 금액. 전기 이월이 잠정 금액이면 잠정·확정 가상 재구성의 차이를 개시분개로 넣고
    보조원장을 확정 금액으로 바꾼다. 결과 info mpa 에 잠정·확정 영업권과 비지배지분, 비교표시 재작성 여부를 남긴다."""
    m = P.m
    c = m.co[s]
    prov = consol_acq.prov_ppa(m, s)
    vp = _virtual(P, s, prov, None)
    vf = _virtual(P, s, m.ppa[s], None)
    gw_p, gw_f = vp.info[s]['acq']['gw'], vf.info[s]['acq']['gw']
    nci_p, nci_f = vp.info[s]['acq']['nci'], vf.info[s]['acq']['nci']
    opened = None
    if c['acq'] < P.F and oe['src'] == '이월':
        L = P.led[s]
        end = P.F - ONE
        vp = _virtual(P, s, prov, end)
        vf = _virtual(P, s, m.ppa[s], end)

        def close(a, b):
            if isinstance(a, list):
                return len(a) == len(b) and all(abs(x - y) <= 1 for x, y in zip(a, b))
            return abs((a or 0) - (b or 0)) <= 1
        keys = [f for f in ('fvd_book', 'gw_book', 'dtl_book') if f in L]
        if all(close(L[f], vp.led[s][f]) for f in keys) and not all(close(L[f], vf.led[s][f]) for f in keys):
            agg = {}
            for sign, E in ((1, vf.E), (-1, vp.E)):
                for e in E:
                    a = e['acct']
                    if a in m.acc and m.acc[a]['type'] in PL:
                        a = m.A['RE']
                    agg[a] = agg.get(a, 0) + sign * e['amt']
            memo = f'{c["name"]} 측정기간 조정: 전기 이월 잠정 금액을 확정 금액으로 소급 재작성'
            for a, v in agg.items():
                if v:
                    P.add(s, '개시', consol_acq.KIND_MP, memo, a, v, f'확정일 {m.mpa[s]["date"].isoformat()}', tag=_tag(P, '개시'),
                          **({'nci': 'OPEN'} if a == m.A['NCI'] else {}))
            for f in MPA_FIELDS:
                if f not in L or f not in vf.led[s]:
                    continue
                if isinstance(L[f], list):
                    L[f] = [x + (y - z) for x, y, z in zip(L[f], vf.led[s][f], vp.led[s][f])]
                else:
                    L[f] = L[f] + (vf.led[s][f] - vp.led[s][f])
            opened = dict(gw_carry=gw_p, gw_restated=gw_f, lines={a: v for a, v in agg.items() if v})
            P.info[s]['mpa_restate'] = sum(v for a, v in agg.items() if a == m.A['RE'])
        elif not all(close(L[f], vf.led[s][f]) for f in keys):
            P.checks.append((f'{s} 측정기간 조정: 전기 이월 보조원장이 잠정·확정 금액 어느 쪽 재구성과도 맞지 않음(이월 자료와 측정기간조정 시트 확인)',
                             L.get('gw_book', 0), 'REVIEW'))
    consol_acq.mpa_info(P, s, gw_f, gw_p, nci_f, nci_p, opened)


def period(m, k, st):
    P = Period(m, k, st)
    consol_fx.apply_acq_rate(m)          # 자본 환율 이력의 취득일 환율(회사 시트 공란일 때)
    P.recon = {}                         # 재구성 개시 가정 기록(개시 확인 표)
    scope = [m.parent] + [s for s in m.subs if in_scope(m, s, k)]
    for s in m.subs:
        if s not in scope and any(v for v in m.bal[s][k].values()):
            if not (m.co[s]['acq'] and m.co[s]['acq'] > P.d):
                continue
            m.errors.append(f'{s}: 기준일{k + 1} 이 취득일 전인데 잔액이 있음')
    P.scope = scope
    # 0) 지분변동 이벤트가 있는 종속기업: 기초 지분율(consol_events)
    consol_events.open_shares(P)
    # 1) 환산
    P.tr[m.parent] = translate(m, m.parent, k, None)
    for s in scope[1:]:
        P.info[s] = {}
        oe = open_equity_of(P, s)
        P.led[s] = copy.deepcopy(st['subs'][s]['led']) if (oe and oe['src'] == '이월') else new_ledger(m, s)
        if oe is None:
            oe = reconstruct(P, s)
        P.info[s]['open'] = oe
        P.tr[s] = translate(m, s, k, oe, disposed=m.disposed_at.get((s, k), False))
        consol_events.adjust_translation(P, s)
    # 2) 처분 이후 이월분만 남은 종속회사 (전기 처분)
    for s, x in ((st or {}).get('subs', {})).items():
        if s not in scope and x.get('carry'):
            carried_lines(P, s, x['carry'])
            rt = x.get('retained')
            if rt and not consol_assoc.handles_retained(m, s):
                P.checks.append((f'{s} 지배력 상실({rt["date"]}) 잔여지분 {rt["cls"]} {rt["r"]:.2%}: 연결 시작 금액 {rt["start"]:,.0f} 을 '
                                 f'{rt["acct"]} 로 이월(지배기업 장부 {rt["book_sep"]:,.0f} 대체). 이후 지분법·공정가치 변동은 엔진 범위 밖, 검토',
                                 rt['start'], 'REVIEW'))
    # 3) 내부거래·미실현 (상향 효과 먼저 모은다)
    ic_entries(P)
    unrealized_inventory(P)
    unrealized_ppe(P)
    consol_ict.period(P, _tag(P, '개시'))   # 내부 대손충당금·사채·리스(U16)
    consol_structure.pre_period(P)       # 다단계: 연결실체 내 수취 배당, 자기주식·평가 보유분 계획
    _prime_retained(P)                   # 지배력 상실 연도에 시작한 잔여지분 지분법의 다음 연도 시작 정보
    consol_assoc.period(P)               # 관계기업·공동기업 지분법(한 줄 연결). 종속기업 보유분 손익은 P.asc_adj
    man = _manual_nci(P)                 # 수기조정 비지배 배분 Y(종속기업 블록 손익)
    # 4) 종속회사별
    for s in scope[1:]:
        c = m.co[s]
        oe = P.info[s]['open']
        disposed = m.disposed_at.get((s, k), False)
        end = c['disp'] if disposed else P.d
        ppa_rf_begin(P, s)
        if c['acq'] >= P.F:
            acquisition(P, s)
        elif oe['src'] == '이월':
            carried_lines(P, s, st['subs'][s]['carry'])
            _unused_open(P, s)
            if consol_policy.gw_amort_months(m.policy, s) and 'gw_am_m' not in P.led[s]:
                # 구 이월 JSON(영업권 상각 누계 없음): 취득일부터 기초까지 상각을 개시분개로 따라잡는다
                P.led[s].update(gw_am_m=0, gw_am_fc=0.0, gw_imp_fc=0.0)
                x = gw_amort(P, s, P.F - ONE, sec='개시', ra=P.tr[s]['ro'], fold=True)
                if x:
                    P.info[s]['gw_catchup'] = x
                    m.assumptions.append(('영업권 상각', s, '전기 이월 자료에 영업권 상각 누계 없음, 취득일부터 기초까지 상각을 개시분개로 반영'
                                          '(자본변동표 기초 이익잉여금도 같은 금액 차감)', x))
        if s in (getattr(m, 'mpa', None) or {}):
            _mpa(P, s, oe)                 # 측정기간 조정(U15): 전기 이월 잠정 금액 재작성, 비교표시 정보
        consol_eqm.unwind(P, s, _tag(P, '개시'), _tag(P, '당기', s))
        X = consol_events.begin(P, s)
        rc = P.tr[s]['rc']
        amort, tax = ppa_amort(P, s, end)
        tax += ppa_tax_change(P, s, k)
        if not (X and consol_events.gw_amort_split(P, s, X, end)):
            gw_amort(P, s, end)
        gw_impairment(P, s)
        sep_impairment(P, s)               # 지배기업 별도 종속기업투자 손상(환입) 되돌림(회사 시트 24·25번째 칸)
        if X:
            # 이벤트 전후 지분율의 기간 가중 평균으로 환산차이·순이익·OCI 를 귀속하고, 배당 검토는 기말 지분율
            consol_events._use(c, X['p_eff'])
        d_gw, d_fvd_p = fx_gw_fvd(P, s, rc)
        ppa_rf_end(P, s, end)
        if X:
            consol_events._use(c, X['p_end'])
        D, Dp = dividends(P, s)
        if X:
            consol_events._use(c, X['p_eff'])
        T = P.tr[s]
        ni_adj = T['ni'] - amort + tax + P.adj.get(s, 0) + P.asc_adj.get(s, 0)
        xx = consol_structure.ni_extra(P, s)
        if xx:
            ni_adj -= xx
        mn = man.get(s, 0)
        if mn:
            # 수기조정 비지배 배분 Y: 조정 순이익에 넣고, 누계는 보조원장(비지배지분 독립 재계산 V07)
            ni_adj += mn
            P.led[s]['man_nci'] = P.led[s].get('man_nci', 0) + mn
            P.info[s]['man_nci'] = mn
        equity_reclass(P, s, X)            # 자본 내부 대체(주식배당·무상증자·결손보전·무상감자): 연결 영향 없음(KC-NCI-018)
        od, od_re = open_diff(P, s)
        ni_adj += od
        P.info[s].update(ni=T['ni'], amort=amort, amort_tax=tax, up_adj=P.adj.get(s, 0), ni_adj=ni_adj, div=D, div_parent=Dp)
        nci_ni, nci_oci = nci_current(P, s, ni_adj, dre_pl=od_re)
        # 지배기업 몫 기타포괄손익 변동 (이익 +). 외부차이 세효과 배분용
        p = c['share']
        oci_parent = {}
        dcta = T['cta'] - T['cta_open']
        if c['foreign']:
            oci_parent[m.A['CTA']] = -(dcta - r0(c['nci'] * dcta)) + d_gw + d_fvd_p
        for a, v in T['eq_hist'].items():
            if m.acc[a]['type'] == '자본-OCI누계':
                dl = v - oe['hist'].get(a, 0)
                oci_parent[a] = oci_parent.get(a, 0) - (dl - r0(c['nci'] * dl))
        P.info[s]['oci_parent'] = oci_parent
        P.info[s].update(nci_ni=-nci_ni, nci_oci=-nci_oci)
        if X:
            consol_events.post(P, s, X)       # 이벤트 분개, 기말 지분율로 바꿈
        sep_impairment_review(P, s)
        outside_basis(P, s)
        if consol_acq.active(m, s):
            consol_acq.contingent(P, s, _tag(P, '개시'), _tag(P, '당기', s))   # 조건부대가 연결 금액 조정(U15, 기준일마다 새로)
        if disposed:
            outside_basis(P, s, target_zero=True)
            disposal(P, s)
    retained_equity_method(P)            # 지배력 상실 연도 잔여지분(관계기업) 상실일 이후 지분법
    # 4-a) 다단계: 자기주식(종속기업 보유 지배기업 주식)·평가 보유분 환원, 지배기업 배당 중 연결실체 수취분, 해외 보유회사 환산
    consol_structure.treasury_and_valuation(P)
    consol_structure.parent_dividends(P)
    consol_structure.fx_holder(P)
    # 4-0) 투자 일시적차이 이연법인세 표시 계정(지배기업 과세주체 순액 기준)
    outside_basis_present(P)
    # 4-1) 지분변동 자본거래 차액(이벤트 일자 순, 정책 계정)과 결과 내역
    consol_events.finalize(P)
    for s in getattr(P, 'ev', {}) or {}:
        P.info[s]['ev'] = consol_events.info(P, s)
    consol_events.period_reviews(P)
    # 5) 수기조정
    for e in m.manual[k]:
        b = e['co'] if e['co'] in m.co else '공통'
        P.add(b, '당기', '수기조정', e['memo'], e['acct'], r0(e['amt']), e['sub'], tag=e['tag'] or P.fy, cf=e['acct'])
        if b in P.led:
            gw_impairment_manual(P, b, e)
    tax_netting(P)                       # 같은 회사 이연법인세·당기법인세 상계 표시(설정, 기본 안 함)
    for s in scope[1:]:
        gw_summary(P, s)
    if consol_structure.active(m):
        consol_structure.simultaneous(P, consol_structure.ni_consolidated(P))
        consol_structure.finish(P)
    return P


NET_KIND = '법인세상계표시'


def _unused_open(P, s):
    """이월 자료로 시작하는 기간에는 첫 기간 기초 입력을 쓰지 않는다. 첫 기준일에 입력이 있으면 알린다."""
    m = P.m
    if P.k or P.m.dates[0] != P.d:
        return
    used = [n for n, x in (('취득시 자본 첫 기간 기초 금액', m.open_eq_in.get(s)), ('투자 이연법인세 기초 잔액', 'ob_open' in m.co[s]),
                           ('첫 기간 전 영업권 손상 누계', (m.gw_imp0 or {}).get(s))) if x]
    if used:
        P.checks.append((f'{s} {", ".join(used)} 입력은 쓰지 않고 04_전기연결 이월 자료로 시작했습니다', 0, 'INFO'))


def tax_netting(P):
    """같은 회사(과세주체)의 이연법인세자산과 부채, 당기법인세자산과 부채를 작은 쪽 금액만큼 상계해 표시한다(K-IFRS 제1012호 문단 71, 74,
    일반기업회계기준 제22장 문단 22.55). 설정에서 켠 때만. 연결조정 이연법인세는 PPA 는 그 종속기업, 미실현손익은 매입회사, 외부차이는 지배기업 몫.
    재무상태표 표시 줄이라 다음 연도로 이월하지 않는다."""
    m = P.m
    net = getattr(m, 'net', None) or {}
    todo = []
    live = [x for x in P.scope if x == m.parent or 'disp' not in P.info.get(x, {})]
    if net.get('dt'):
        bal = {x: {a: P.tr[x]['krw'].get(a, 0) for a in (m.A['DTA'], m.A['DTL'])} for x in live}
        for e in P.E:
            if e['acct'] not in (m.A['DTA'], m.A['DTL']) or e['kind'] in ('미실현재고', '미실현유형자산'):
                continue
            x = m.parent if e['kind'] == '외부차이이연법인세' or e['blk'] not in m.co else e['blk']
            if x in bal:
                bal[x][e['acct']] += e['amt']
        for (seller, buyer, inv, cogs), u in P.un_inv.items():
            if buyer in bal:
                bal[buyer][m.A['DTA']] += dtax(u, P.un_tax['inv'].get((seller, buyer, inv, cogs), m.co[buyer]['tax']))
        for e in m.un_ppe:
            if e['no'] in P.un_ppe and e['buyer'] in bal:
                u = ppe_parts(P, e)[2]
                bal[e['buyer']][m.A['DTA']] += dtax(u, P.un_tax['ppe'].get(e['no'], m.co[e['buyer']]['tax']))
        todo += [(x, '이연법인세', m.A['DTA'], m.A['DTL'], v[m.A['DTA']], -v[m.A['DTL']]) for x, v in bal.items()]
    a, b = net.get('cta'), net.get('ctl')
    if a or b:
        bad = [x for x, t in ((a, '자산'), (b, '부채')) if x not in m.acc or m.acc[x]['type'] != t]
        if bad:
            m.errors.append(f'설정: 상계 표시할 당기법인세 계정 {", ".join(x or "(공란)" for x in bad)} 이 잔액 계정에 없거나 유형이 다름')
        else:
            todo += [(x, '당기법인세', a, b, P.tr[x]['krw'].get(a, 0), -P.tr[x]['krw'].get(b, 0)) for x in live]
    for x, nm, aa, bb, va, vb in todo:
        v = r0(min(va, vb))
        if v <= 0:
            continue
        blk = '공통' if x == m.parent else x
        memo = f'{m.co[x]["name"]} {nm} 자산·부채 상계 표시'
        P.add(blk, '당기', NET_KIND, memo, bb, v, '같은 과세주체', tag=P.fy)
        P.add(blk, '당기', NET_KIND, memo, aa, -v, '같은 과세주체', tag=P.fy)
        P.net_rows = getattr(P, 'net_rows', []) + [dict(co=x, what=nm, asset=va, liab=vb, net=v)]


def close_state(m, P):
    """회계연도말 기준일의 상태를 다음 연도 개시용으로 만든다."""
    st = dict(fy_end=P.d.isoformat(), subs={}, un_inv=dict(P.un_inv), un_ppe=dict(P.un_ppe),
              un_tax=dict(inv=dict(P.un_tax.get('inv', {})), ppe=dict(P.un_tax.get('ppe', {}))))
    if getattr(P, 'un_ppe_x', None):
        st['un_ppe_x'] = dict(P.un_ppe_x)
    if getattr(P, 'ic_exp_rev', None):
        st['ic_exp_rev'] = list(P.ic_exp_rev)      # M20 추가 조정 개월·금액(있을 때만)
    for s in P.scope[1:]:
        T = P.tr[s]
        disposed = 'disp' in P.info[s]
        eq_fc = dict(T['eq_fc'])
        eq_hist = dict(T['eq_hist'])
        re = m.A['RE']
        eq_fc[re] = eq_fc.get(re, 0) - T['ni_fc']
        eq_hist[re] = eq_hist.get(re, 0) - T['ni']
        st['subs'][s] = dict(eq_fc=eq_fc, eq_hist=eq_hist, cta=T['cta'], rate=T['rc'], led=copy.deepcopy(P.led[s]),
                             carry=make_carry(m, P, s), disposed=disposed)
        if (P.info[s].get('ob') or {}).get('rate') is not None and not disposed:
            st['subs'][s]['ob_rt'] = P.info[s]['ob']['rate']     # 투자 이연법인세 적용 세율(다음 연도 세율 변동 판정)
        loc = (P.info[s].get('disp') or {}).get('loc')
        if loc and loc.get('r'):
            # 다음 연도 시작 금액(K-IFRS 공정가치, 일반기업회계기준 장부금액 승계). 이후 지분법·금융자산 처리는 엔진 범위 밖
            st['subs'][s]['retained'] = dict(date=m.co[s]['disp'].isoformat(), cls=loc['cls'], r=loc['r'], acct=loc['acct_con'],
                                             start=loc['t_r'], acct_sep=loc['acct_sep'], book_sep=loc['b_r'], cta_keep=loc['cta_keep'])
            if loc['cls'] in ('관계기업', '공동기업'):
                st['subs'][s]['retained'].update(consol_assoc.retained_extra(P, s))   # 다음 연도 지분법 시작(U20)
        q = consol_eqm.close_state(P, s)
        if q:
            st['subs'][s]['eqm'] = q
        if s in (getattr(m, 'events', None) or {}):
            st['subs'][s]['share'] = m.co[s]['share']     # 이벤트 후 지분율(V26)
    for s, x in ((P.st or {}).get('subs', {})).items():
        if s not in P.scope and x.get('carry'):
            st['subs'][s] = dict(x)
            if any(e['blk'] == s and e['sec'] != '개시' for e in P.E):
                # 전기 처분 종속기업 블록에 당기 분개(남긴 미실현 조정의 실현)가 있으면 이월을 다시 접는다
                st['subs'][s]['carry'] = make_carry(m, P, s)
    if consol_assoc.active(m):
        st['assoc'] = consol_assoc.close_state(P)
    consol_ict.close_state(P, st)
    if getattr(P, 'eqtx', None) is not None:
        st['eqtx'] = dict(close=dict(P.eqtx['close']))      # 자본거래 차액 누계(V18, 일반기업회계기준 차감 순서)
    return st
