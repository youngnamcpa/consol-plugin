# -*- coding: utf-8 -*-
"""종속기업 우선주와 보통주 외 비지배 요소(작업 단위 U19).

종속기업 순자산을 보통주주지분과 우선주주지분으로 나누고 비지배지분 = 보통주 비지배 몫 + 우선주 비지배 몫으로 계산한다.
시트가 없으면 아무것도 하지 않는다(결과 불변).

입력
  00_연결구조 우선주 시트(HEAD)      종속기업 요소 한 행. 요소 = 우선주(종속기업당 한 행) 또는 기타(전환권·주식선택권 등
                                      청산 시 순자산 비례 몫이 없는 자본 분류 요소, 순이익 배분 없음)
  00_연결구조 우선주기간 시트(PHEAD)  종속기업 x 기준일 행: 당기 이익 귀속 결의 배당(우선주, 보통주), 과거 미달 배당 반영액, 약정 배당 덮어쓰기
  02_내부거래 배당 시트 끝 칸         배당 구분(보통주/우선주/취득전, 공란 = 보통주). 우선주 지급 배당은 우선주 몫에서 빠진다

계산(기능통화 = 표시통화. 해외 종속기업은 범위 밖 V01)
  분배 비율 k = 입력 또는 우선주 자본금 / (보통주 자본금 + 우선주 자본금)
  취득일 우선주 몫 Q0 = 잔여재산 분배 참가면 k x 식별가능 순자산 공정가치, 아니면 우선 회수액(공란 = 우선주 자본금) + 취득일 미지급 누적 배당
  기간 우선주 몫 순이익 NIp (일반기업회계기준 제4장 문단 실4.15 ⑵, K-IFRS 제1110호 문단 B95)
    Dp = 누적적: 약정 배당(배당률 x 자본금 x 취득 후 경과월/12, 결의 무관) + 과거 미달 반영액, 비누적적: 당기 이익 귀속 결의액
    비참가적 NIp = Dp, 참가적 NIp = Dp + (조정 순이익 - Dp - Dc) x 참가 비율(비누적적이고 우선주 결의가 없으면 Dc = 0)
  우선주 몫 Q = 기초 + NIp + k x (기타포괄손익·이익잉여금 직접 변동, 잔여재산 참가만) - 우선주 지급 배당
  비지배 순이익 = n_c x (조정 순이익 - NIp) + n_p x NIp. 상향 미실현은 조정 순이익에 들어 있어 같은 방식으로 나뉜다(실4.24)
  취득일 비지배 = n_c x (순자산 FV - D) + 우선주 측정액 + 기타 요소 측정액
    측정액: 일반기업회계기준 n_p x Q0. K-IFRS 는 잔여재산 참가 우선주 n_p x Q0(비례 몫), 그 밖 요소는 입력 공정가치(제1103호 문단 19)
    D(분모 차감): 일반기업회계기준과 잔여재산 참가 우선주는 Q0. K-IFRS 비적격 요소는 정책 파라미터 nci_component_denominator(gross 기본 0)
  지배기업 보유 우선주 취득원가 Cp: K-IFRS 는 이전대가에 넣어 영업권, 일반기업회계기준은 Cp - 지배 몫 Q0 를 자본(실4.13)
  비지배지분 독립식(V07): n_c x (조정 순자산 - Q) + n_p x Q + 취득일 측정 차이(n_c x (Q0 - D) + 측정액 - n_p x Q0 + 기타 측정액)
"""
from consol_common import months_between, r0, s_, n_
import consol_policy

SHEET = '우선주'
PSHEET = '우선주기간'
HEAD = ['회사코드(종속기업)', '요소(우선주/기타. 기타 = 전환권·주식선택권 등 청산 시 순자산 비례 몫이 없는 자본 분류 요소)', '요소명',
        '누적 여부(누적/비누적)', '참가 여부(참가/비참가)', '분배 비율(참가·잔여재산, 공란 = 우선주 자본금 / (보통주 + 우선주 자본금))',
        '잔여재산 분배 참가(Y/N, Y = 순자산을 분배 비율로 나눔)', '약정 배당률(연, 우선주 자본금 기준)', '우선주 자본금(액면 총액, 기능통화)',
        '우선 회수액(잔여재산 비참가, 공란 = 우선주 자본금)', '보통주 자본금(기능통화, 분배 비율 계산용)', '취득일 미지급 누적 배당(기능통화)',
        '연결실체 보유 비율(요소 중 지배기업 보유분, 0~1)', '지배기업 우선주 투자 계정(지배 장부)', '지배기업 우선주 취득원가(표시통화, 지배력 획득일 취득)',
        '취득일 측정액(비지배 보유분, 표시통화. K-IFRS 비례 몫이 없는 요소는 공정가치 필수)', '금융부채 분류(Y/N, 상환·풋 조건으로 연결에서 부채)',
        '우선주 자본 계정(종속 장부, 선택)', '비고']
PHEAD = ['회사코드(종속기업)', '기준일 번호', '우선주 배당 결의액(당기 이익 귀속, 기능통화)', '보통주 배당 결의액(당기 이익 귀속, 기능통화)',
         '과거 미달 우선주 배당 중 당기 반영액(기능통화)', '당기 약정 우선주 배당(공란 = 배당률 x 자본금 x 취득 후 경과월 / 12)', '비고']
NUMCOLS = (6, 8, 9, 10, 11, 12, 13, 15, 16)
PNUMCOLS = (3, 4, 5, 6)
DIV_CLASSES = ('보통주', '우선주', '취득전')


def _blank(v):
    return v is None or s_(v) == ''


def _yes(v):
    return s_(v).upper().startswith('Y')


def active(m, s=None):
    x = getattr(m, 'pref', None) or {}
    return bool(x) if s is None else s in x


def parse(raw, m):
    """우선주 시트·우선주기간 시트를 읽어 m.pref {종속: dict}, m.pref_per {(종속, k): dict} 를 만든다. 결함은 m.errors."""
    m.pref = {}
    m.pref_per = {}
    rows = [r for r in raw.get(SHEET, []) if s_(r[0])]
    prow = [r for r in raw.get(PSHEET, []) if s_(r[0])]
    for k in range(m.K):
        for d in m.div[k]:
            if d['cls'] == '우선주' and not any(s_(r[0]) == d['payer'] and s_(r[1]).replace(' ', '').startswith('우선') and not _yes(r[16] if len(r) > 16 else None)
                                               for r in rows):
                m.errors.append(f'배당: 기준일{k + 1} {d["payer"]} 우선주 배당 행인데 우선주 시트 우선주 행이 없음(금융부채 우선주 배당은 종속 장부 이자비용)')
    if not rows and not prow:
        return
    E = m.errors
    gaap_fv = consol_policy.pref_nonqual_fair_value(m.policy)
    for r in rows:
        r = list(r) + [None] * (len(HEAD) - len(r))
        s = s_(r[0])
        if s not in m.subs:
            E.append(f'우선주: 회사코드 {s} 가 회사 시트의 종속기업이 아님')
            continue
        x = m.pref.setdefault(s, dict(pref=None, others=[], liab=False))
        kind = s_(r[1]).replace(' ', '')
        h = n_(r[12])
        if not 0 <= h <= 1:
            E.append(f'우선주: {s} 연결실체 보유 비율 {r[12]} 은 0 이상 1 이하')
            continue
        meas = None if _blank(r[15]) else n_(r[15])
        name = s_(r[2]) or kind or '우선주'
        if kind.startswith('기타'):
            if meas is None:
                E.append(f'우선주: {s} 기타 자본요소 {name} 취득일 측정액 공란(K-IFRS 제1103호 문단 19 후단 공정가치 등)')
                continue
            if h:
                E.append(f'우선주: {s} 기타 자본요소 {name} 의 연결실체 보유분은 범위 밖(보유 비율 0 으로 입력)')
                continue
            x['others'].append(dict(name=name, meas=meas))
            if not gaap_fv:
                m.assumptions.append(('우선주', s, f'기타 자본요소 {name}: 일반기업회계기준 명문 없음, 입력 측정액을 비지배지분으로 유지', meas))
            continue
        if not kind.startswith('우선'):
            E.append(f'우선주: {s} 요소 "{s_(r[1])}" 는 우선주 또는 기타')
            continue
        if x['pref'] is not None:
            E.append(f'우선주: {s} 우선주 행이 둘 이상(종속기업당 한 종류만 지원)')
            continue
        par = n_(r[8])
        cum = s_(r[3]).replace(' ', '').startswith('누적')
        part = s_(r[4]).replace(' ', '').startswith('참가')
        resid = _yes(r[6])
        rate = n_(r[7])
        com = n_(r[10])
        kin = None if _blank(r[5]) else n_(r[5])
        if kin is None:
            kin = par / (par + com) if (par + com) > 0 and com > 0 else None
        if (part or resid) and kin is None:
            E.append(f'우선주: {s} 참가적 또는 잔여재산 참가 우선주는 분배 비율 또는 보통주 자본금 필수')
            continue
        if kin is not None and not 0 <= kin <= 1:
            E.append(f'우선주: {s} 분배 비율 {kin} 은 0 이상 1 이하')
            continue
        if par <= 0 and not resid:
            E.append(f'우선주: {s} 우선주 자본금(액면 총액) 필수')
            continue
        liab = _yes(r[16])
        cap_acct = s_(r[17])
        if liab:
            t = (m.acc.get(cap_acct) or {}).get('type') if cap_acct else None
            if t and t.startswith('자본'):
                E.append(f'우선주: {s} 금융부채 분류 우선주인데 종속 장부 계정 {cap_acct} 이 자본. 연결 분류(K-IFRS 제1032호 문단 18, AG29)대로 '
                         '종속기업 잔액을 부채로 입력(배당은 이자비용)')
                continue
            x['liab'] = True
            m.assumptions.append(('우선주', s, '금융부채 분류 우선주: 비지배지분이 아님(배분 제외), 배당은 종속기업 장부 이자비용', par))
            continue
        acct = s_(r[13])
        cost = n_(r[14])
        if (cost or h) and not acct and cost:
            E.append(f'우선주: {s} 지배기업 우선주 취득원가가 있으면 투자 계정 필수')
            continue
        if acct and acct not in m.acc:
            E.append(f'우선주: {s} 지배기업 우선주 투자 계정 {acct} 이 잔액 계정에 없음')
            continue
        x['pref'] = dict(name=name, cum=cum, part=part, resid=resid, k=kin or 0.0, rate=rate, par=par,
                         claim=par if _blank(r[9]) else n_(r[9]), arrears0=n_(r[11]), h=h, acct=acct, cost=cost, meas=meas)
    for s, x in m.pref.items():
        c = m.co[s]
        bad = []
        if c['foreign']:
            bad.append('해외 종속기업')
        if s in (getattr(m, 'events', None) or {}):
            bad.append('지분변동 이벤트')
        if c['disp']:
            bad.append('처분')
        if getattr(m, 'st', None):
            bad.append('소유관계 시트(다단계)')
        if s in (getattr(m, 'steps', None) or {}):
            bad.append('단계취득')
        if bad:
            E.append(f'우선주: {s} 우선주·기타 자본요소와 {", ".join(bad)} 동시 사용은 범위 밖')
        p = x['pref']
        if p and p['acct']:
            accts = list(c.get('inv_accts') or [c['inv_acct']])
            if p['acct'] not in accts:
                c['inv_accts'] = sorted(set(accts + [p['acct']]))
        if p and p['meas'] is not None and not gaap_fv:
            m.assumptions.append(('우선주', s, '일반기업회계기준: 우선주 취득일 측정액 입력은 쓰지 않음(우선주주지분 x 비지배 비율)', p['meas']))
        if p and not p['resid'] and gaap_fv and p['meas'] is None and p['h'] < 1:
            m.assumptions.append(('우선주', s, 'K-IFRS 잔여재산 비참가 우선주 취득일 공정가치 미입력: 우선주주지분 x 비지배 비율로 계산(REVIEW)', '-'))
        x['nonqual_review'] = bool(p and not p['resid'] and gaap_fv and p['meas'] is None and p['h'] < 1)
    for r in prow:
        r = list(r) + [None] * (len(PHEAD) - len(r))
        s = s_(r[0])
        k = int(n_(r[1])) - 1
        if s not in m.pref or not m.pref[s]['pref']:
            E.append(f'우선주기간: {s} 는 우선주 시트 우선주 행이 있는 종속기업이 아님')
            continue
        if not 0 <= k < m.K:
            E.append(f'우선주기간: {s} 기준일 번호 {s_(r[1])} 범위 밖')
            continue
        if (s, k) in m.pref_per:
            E.append(f'우선주기간: {s} 기준일{k + 1} 행 중복')
            continue
        m.pref_per[(s, k)] = dict(decl_p=n_(r[2]), decl_c=n_(r[3]), arrears=n_(r[4]), due=None if _blank(r[5]) else n_(r[5]))
        if n_(r[4]) and gaap_fv:
            m.assumptions.append(('우선주', f'{s} 기준일{k + 1}', 'K-IFRS 과거 미달 우선주 배당 당기 반영액 입력: 제1110호 문단 B95 는 당기 배당 조정(검토)',
                                  n_(r[4])))


def _nc(m, s):
    return m.co[s]['nci']


def due(m, P, s, end):
    """당기 약정 우선주 배당(누적적). 입력 덮어쓰기가 없으면 배당률 x 자본금 x 취득 후 경과월 / 12."""
    p = m.pref[s]['pref']
    row = m.pref_per.get((s, P.k)) or {}
    if row.get('due') is not None:
        return row['due'], None
    start = max(P.F, m.co[s]['acq'])
    mon = months_between(start, end, m.half)
    return p['rate'] * p['par'] * mon / 12, mon


def ni_share(m, P, s, ni_adj, end):
    """우선주 몫 순이익 NIp 와 계산 내역."""
    p = m.pref[s]['pref']
    row = m.pref_per.get((s, P.k)) or {}
    decl_p, decl_c, arr = row.get('decl_p', 0.0), row.get('decl_c', 0.0), row.get('arrears', 0.0)
    dv, mon = due(m, P, s, end)
    if p['cum']:
        Dp = dv + arr
    else:
        Dp = decl_p
    Dc = decl_c if (p['cum'] or decl_p) else 0.0
    nip = Dp + (ni_adj - Dp - Dc) * p['k'] if p['part'] else Dp
    return nip, dict(due=dv, months=mon, decl_p=decl_p, decl_c=decl_c, arrears=arr, Dp=Dp, Dc=Dc)


def acq_terms(m, s, fv_net):
    """취득일 우선주 몫 Q0, 측정액, 분모 차감 D, 지배기업 우선주 차액. fv_net = 식별가능 순자산 공정가치(표시통화, 국내)."""
    x = m.pref[s]
    p = x['pref']
    pol = m.policy
    fvq = consol_policy.pref_nonqual_fair_value(pol)
    n_c = _nc(m, s)
    q0, mp, h, cost = 0.0, 0.0, 0.0, 0.0
    nonqual = 0.0
    if p:
        q0 = p['k'] * fv_net if p['resid'] else p['claim'] + p['arrears0']
        h = p['h']
        cost = p['cost']
        n_p = 1 - h
        if fvq and not p['resid'] and p['meas'] is not None:
            mp = p['meas']
        else:
            mp = n_p * q0
        if fvq and not p['resid']:
            nonqual += mp
    mo = sum(o['meas'] for o in x['others'])
    nonqual += mo
    denom = consol_policy.pref_denominator(pol)
    D = (q0 if (p and (p['resid'] or not fvq)) else 0.0) + (nonqual if denom == 'net' else 0.0)
    return dict(q0=q0, mp=mp, mo=mo, D=D, h=h, cost=cost, n_c=n_c, n_p=(1 - h) if p else 0.0, denom=denom,
                ep=h * q0, cap=consol_policy.pref_acq_to_capital(pol))


def acquisition_lines(P, s, lines, fv_net_krw, memo_n):
    """consol_entries.acquisition 에서: 비지배지분 줄과 지배기업 우선주 투자 제거 줄을 넣고 비지배 금액(부호, 대변 -)을 돌려준다."""
    m = P.m
    L = P.led[s]
    t = acq_terms(m, s, fv_net_krw)
    nci_c = r0(t['n_c'] * (fv_net_krw - t['D']))
    nci = -(nci_c + r0(t['mp']) + sum(r0(o['meas']) for o in m.pref[s]['others']))
    lines.append((m.A['NCI'], nci, f'비지배지분 = 보통주 {t["n_c"]:.4%} x (순자산 공정가치 - {t["D"]:,.0f}) + 우선주·기타 요소 측정액'))
    p = m.pref[s]['pref']
    if p and p['cost']:
        lines.append((p['acct'], -r0(p['cost']), '지배기업 우선주 투자 제거'))
        if t['cap']:
            # 일반기업회계기준 제4장 문단 실4.13: 우선주주지분 환급, 차액 연결자본잉여금(부족분 연결이익잉여금). 영업권에서 뺀다
            d = r0(p['cost']) - r0(t['ep'])
            if d > 0:
                lines.append((m.A['RE'], d, '우선주 취득원가 > 우선주주지분 지배 몫: 연결이익잉여금 차감(실4.13 ⑵)'))
            elif d < 0:
                a, disc = consol_policy.pref_capital_accounts(m.policy)[0]
                m.ensure(a, '자본-기타', disc)
                lines.append((a, d, '우선주주지분 지배 몫 > 우선주 취득원가: 연결자본잉여금(실4.13 ⑴)'))
    L['pref'] = dict(q=t['q0'], q0=t['q0'], D=t['D'], mp=t['mp'], mo=t['mo'], n_c=t['n_c'], n_p=t['n_p'])
    P.info[s]['pref_acq'] = dict(t, nci=-nci, nci_c=nci_c)
    return nci


def reconstruct_open(P, s, start, end):
    """이월 없는 재구성(취득일 ~ 기초 전일): 우선주 몫 = 취득일 + 누적 약정 배당(누적적, 지급 배당 없음 가정). 증가분 dQ 를 돌려준다."""
    m = P.m
    p = m.pref[s]['pref']
    if not p or not p['cum']:
        dq = 0.0
    else:
        dq = p['rate'] * p['par'] * months_between(start, end, m.half) / 12
    P.checks.append((f'{s} 우선주: 전기 이월 자료 없이 재구성. 기초 우선주 몫 = 취득일 몫 + 누적 약정 배당(지급 배당·참가분 없음 가정). 이월 자료로 확인',
                     dq, 'REVIEW'))
    return dq


def n_oci(m, s, L):
    """기타포괄손익·이익잉여금 직접 변동의 비지배 비율(잔여재산 참가 우선주만 분배 비율로 우선주에 나눈다)."""
    p = m.pref[s]['pref']
    n_c = _nc(m, s)
    if not p or not p['resid']:
        return n_c
    return n_c * (1 - p['k']) + (1 - p['h']) * p['k']


def k_res(m, s):
    p = m.pref[s]['pref']
    return p['k'] if (p and p['resid']) else 0.0


def nci_ni(P, s, ni_adj, end):
    """비지배 순이익(원, 이익 +)과 내역. 우선주 몫 Q 에 NIp 를 더한다."""
    m = P.m
    L = P.led[s]
    p = m.pref[s]['pref']
    n_c = _nc(m, s)
    if not p:
        return r0(n_c * ni_adj), dict(nip=0.0)
    nip, det = ni_share(m, P, s, ni_adj, end)
    n_p = 1 - p['h']
    x = r0(n_c * (ni_adj - nip) + n_p * nip)
    det.update(nip=nip, q_open=L['pref']['q'], ni_adj=ni_adj, n_c=n_c, n_p=n_p)
    L['pref']['q'] += nip
    return x, det


def close(P, s, oci_tot, dre, paid):
    """기간 끝: 잔여재산 참가 우선주 몫에 OCI·직접 변동 분배, 우선주 지급 배당 차감. P.info[s]['pref'] 완성."""
    m = P.m
    L = P.led[s]
    if 'pref' not in L:
        return
    kr = k_res(m, s)
    L['pref']['q'] += kr * (oci_tot + dre) - paid
    d = P.info[s].setdefault('pref', {})
    d.update(oci=oci_tot, dre=dre, k_res=kr, paid=paid, q_close=L['pref']['q'], q0=L['pref']['q0'], D=L['pref']['D'],
             mp=L['pref']['mp'], mo=L['pref']['mo'])
    if m.pref[s].get('nonqual_review'):
        P.checks.append((f'{s} 우선주(잔여재산 비참가): K-IFRS 취득일 공정가치 미입력, 우선주주지분 x 비지배 비율로 측정(제1103호 문단 19 후단 확인)',
                         L['pref']['q0'], 'REVIEW'))


def expected(m, P, s, base):
    """비지배지분 독립식. base = 조정 순자산(순자산 + FV차액 - 상향 미실현, 원)."""
    L = P.led[s]
    x = L.get('pref')
    if not x:
        return None
    n_c, n_p = x['n_c'], x['n_p']
    q = x['q']
    adj = n_c * (x['q0'] - x['D']) + x['mp'] - n_p * x['q0'] + x['mo']
    return r0(n_c * (base - q)) + r0(n_p * q + adj)


def parent_share(m, P, s, base):
    """투자 일시적차이 장부금액용 지배기업 몫 순자산(원)."""
    e = expected(m, P, s, base)
    return None if e is None else base - e
