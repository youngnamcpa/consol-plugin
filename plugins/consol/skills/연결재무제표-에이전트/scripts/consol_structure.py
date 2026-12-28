# -*- coding: utf-8 -*-
"""다단계·복잡 지배구조(작업 단위 U21): 소유관계 시트, 소유 행렬, 지배력 판단, 유효지분율, 직접 비지배율, 상호보유.

입력 00_연결구조 소유관계 시트(HEAD). 시트가 없거나 비어 있으면 회사 시트 지분율 = 지배기업 직접 보유로 해석하고
이 모듈은 모델을 바꾸지 않는다(기준선 결과 그대로). 지배기업 직접 보유 행만 있고 회사 시트와 같으면 역시 바꾸지 않는다.

계산 (기호: a_jk = 회사 j 가 보유한 회사 k 지분율, d_k = 지배기업 직접 보유, A = 종속기업 간 소유 행렬)
  지배력 판단: 지배기업과 지배하는 종속기업이 보유한 의결권 단순합산 > 50%(지분율 곱 아님, KC-STR-003)
  지배력 획득일 c_k: 보유분 유효일 max(보유회사 취득일, 보유회사 지배력 획득일)을 차례로 더해 50% 를 넘는 첫 날
  유효지분율 e = d (I - A)^-1 (KC-STR-002, 019). 직접 비지배율 n_k = 1 - d_k - Σ_j a_jk (KC-STR-004, 019)
  종속기업 k 블록의 순이익·기타포괄손익·환산차이 비지배 몫 = (1 - e_k) x 조정 순이익(직접 n_k + 보유회사 비지배를 통한 간접)
  취득시점 비지배지분 = n_k x 식별가능 순자산 공정가치, 배당 비지배 몫 = n_k x 지급액(보유회사의 수취 배당은 보유회사 조정 순이익에서 뺀다)
  보유회사별 투자·자본 상계(KC-STR-007): 취득일 보유분 원가를 각각 제거, 영업권 = 원가 합 + 비지배 - 순자산 공정가치.
    보유분 영업권 G_hk = 원가_hk - a_hk x 순자산 공정가치. 영업권 비지배 비율 γ_k = Σ_h (1 - e_h) G_hk / G_k (상각·환산 배분)
  종속기업 간 상호보유: 같은 e(연립방정식 해와 같다). 귀속 X = (I - A)^-1 NI', 비지배 = Σ n_k X_k (V24 대사)
  종속기업이 보유한 지배기업 주식: 자기주식법(K-IFRS 제1032호 문단 33, 일반기업회계기준 제4장 문단 실4.16). 연결 원가로 자기주식,
    종속기업 장부의 평가·처분손익 제거, 처분대가 - 연결 원가 = 자본(K-IFRS 자기주식처분손익, 일반기업회계기준 제15장 문단 15.9
    처분이익 자본잉여금, 손실은 처분이익과 상계 후 자본조정), 보유 종속기업 주주(지배 e, 비지배 1 - e)에 배분(KC-STR-017)
    정책 파라미터 mutual_parent_method = simultaneous 이면 당기순이익 귀속만 전통적 연립방정식(X_P = NI'_P + Σ a_Pj X_j,
    X_j = NI'_j + Σ a_jk X_k + b_j X_P, 지배 = (1 - Σ b_j) X_P)으로 바꾸고 REVIEW
범위 밖(V01): 지배 이후 연결실체 내 추가 취득 보유분, 다단계 종속기업의 지분변동·처분 이벤트, 종속기업 보유분 지분법 장부,
  해외 보유회사의 자기주식·평가 보유분. FVOCI 지배기업 주식 처분은 자기주식 처분(자본거래)으로 보고, 보유회사가 기타포괄손익 누계를
  이익잉여금으로 옮긴 금액(소유관계 16번째 칸, 제1109호 문단 B5.7.1)은 되돌린다(공란 = 대체 없음, REVIEW). REVIEW: 지배력 획득 전 연결실체 보유분(단계취득 재측정 없음),
  해외 중간지배기업(보유 투자주식 환산차이는 역사적 원가로 되돌림, KC-FX-020), 의결권 과반 미달 종속기업, 간접 보유 종속기업 외부차이
"""
import datetime as dt

from consol_common import s_, n_, to_date, r0, PL, EQUITY

SHEET = '소유관계'
HEAD = ['보유회사', '피보유회사', '보유 지분율', '취득일(공란 = 회사 시트 취득일)', '의결권 비율(공란 = 지분율)',
        '보유회사 장부 분류(원가/FVOCI/FVPL, 공란 = 원가)', '투자주식 계정(보유회사 장부, 공란 = 회사 시트 투자주식 계정)',
        '취득원가(보유회사 기능통화, 공란 = 자동)', '연결 기준 원가(지배력 획득일 공정가치, 공란 = 취득원가)',
        '평가손익 계정(FVOCI 누계 또는 FVPL 평가손익)', '처분일(지배기업 주식)', '처분 비율(보유분 중, 공란 = 전부)',
        '처분대가(표시통화)', '처분손익 계정(보유회사 장부)', '비고',
        'FVOCI 처분 시 기타포괄손익 누계의 이익잉여금 대체액(보유회사 장부, 이익잉여금 증가 +, 공란 = 대체 없음)']
NUMCOLS = (8, 9, 13, 16)
DATECOLS = (4, 11)
CLASSES = {'': '원가', '원가': '원가', 'FVOCI': 'FVOCI', '기타포괄손익-공정가치': 'FVOCI', '매도가능증권': 'FVOCI',
           'FVPL': 'FVPL', '당기손익-공정가치': 'FVPL', '단기매매증권': 'FVPL'}
TS_KIND = '자기주식'           # 종속기업 보유 지배기업 주식(매 기준일 다시 만든다, 이월하지 않음)
VAL_KIND = '보유분평가환원'     # 종속기업이 공정가치로 측정한 종속기업 주식 평가 환원(매 기준일 다시 만든다)
FXH_KIND = '보유회사환산'       # 해외 중간지배기업 보유 투자주식 환산차이 환원
SIM_KIND = '상호보유귀속'       # 전통법(연립방정식) 순이익 귀속 차이
NO_CARRY = (TS_KIND, VAL_KIND)
TS_ACCT = ('자기주식(종속기업 보유 지배기업 주식)', '자기주식')
EPS = 1e-9
NEG = dt.date.min


def _solve(M, b):
    """가우스 소거. 특이하면 None."""
    n = len(M)
    A = [list(map(float, M[i])) + [float(b[i])] for i in range(n)]
    for c in range(n):
        p = max(range(c, n), key=lambda r: abs(A[r][c]))
        if abs(A[p][c]) < 1e-12:
            return None
        A[c], A[p] = A[p], A[c]
        for r in range(n):
            if r != c and A[r][c]:
                f = A[r][c] / A[c][c]
                for j in range(c, n + 1):
                    A[r][j] -= f * A[c][j]
    return [A[i][n] / A[i][i] for i in range(n)]


def _scc(nodes, edges):
    """타잔 강연결요소. edges: {노드: [다음 노드]}"""
    idx, low, on, st, out = {}, {}, set(), [], []
    cnt = [0]

    def visit(v):
        idx[v] = low[v] = cnt[0]
        cnt[0] += 1
        st.append(v)
        on.add(v)
        for w in edges.get(v, []):
            if w not in idx:
                visit(w)
                low[v] = min(low[v], low[w])
            elif w in on:
                low[v] = min(low[v], idx[w])
        if low[v] == idx[v]:
            comp = []
            while True:
                w = st.pop()
                on.discard(w)
                comp.append(w)
                if w == v:
                    break
            out.append(comp)
    for v in nodes:
        if v not in idx:
            visit(v)
    return out


def active(m):
    st = getattr(m, 'st', None)
    return bool(st and st.get('multi'))


# ------------------------------------------------------------------ 입력
def parse(raw, m):
    """소유관계 시트를 읽어 m.st 를 만든다. 회사 시트 처리(지분율 검사) 전에 부른다. 시트가 비면 m.st = None."""
    m.st = None
    rows = [(i, r) for i, r in enumerate(raw.get(SHEET, []), 2) if s_(r[0]) or s_(r[1])]
    if not rows:
        return
    P = m.parent
    st = dict(multi=False, hold={}, treasury=[], v23=[], reviews=[], errors=[], order=[], scc=[], e={}, n={}, ctrl={}, vote={})
    seen = set()
    for i, r in rows:
        r = list(r) + [None] * (len(HEAD) - len(r))
        h, j = s_(r[0]), s_(r[1])
        where = f'소유관계 {i}행 {h} 보유 {j}'
        if h not in m.co or j not in m.co:
            m.errors.append(f'{where}: 회사 시트에 없는 회사코드')
            continue
        if h == j:
            m.errors.append(f'{where}: 보유회사와 피보유회사가 같음')
            continue
        if (h, j) in seen:
            m.errors.append(f'{where}: 같은 보유회사·피보유회사 행이 두 번')
            continue
        seen.add((h, j))
        a = n_(r[2])
        v = n_(r[4]) if s_(r[4]) != '' else a
        if not (0 < a <= 1) and not (a == 0 and j != P and v > 0):
            # 지분 0% 는 의결권(위임·계약) 행만 받는다(K-IFRS 제1103호 문단 44: 순자산 전부 비지배지분)
            m.errors.append(f'{where}: 보유 지분율은 0 초과 1 이하(지분 0% 는 의결권 비율 칸에 지배 의결권을 넣을 때만)')
            continue
        if not (0 <= v <= 1):
            m.errors.append(f'{where}: 의결권 비율은 0 이상 1 이하')
            v = a
        cls = CLASSES.get(s_(r[5]).upper() if s_(r[5]).isascii() else s_(r[5]))
        if cls is None:
            m.errors.append(f'{where}: 보유회사 장부 분류 "{s_(r[5])}" 는 원가/FVOCI/FVPL 중 하나')
            cls = '원가'
        x = dict(h=h, j=j, a=a, v=v, t=to_date(r[3]), cls=cls, acct=s_(r[6]), cost=(n_(r[7]) if s_(r[7]) != '' else None),
                 con=(n_(r[8]) if s_(r[8]) != '' else None), val=s_(r[9]), disp=to_date(r[10]),
                 ratio=(n_(r[11]) if s_(r[11]) != '' else None), proceeds=n_(r[12]), gain=s_(r[13]), row=i,
                 tr=(n_(r[15]) if s_(r[15]) != '' else None))
        if j == P:
            if h == P:
                m.errors.append(f'{where}: 지배기업 자기주식은 지배기업 장부 자본으로 입력')
                continue
            st['treasury'].append(x)
        else:
            if x['disp'] or x['ratio'] is not None or x['proceeds'] or x['tr'] is not None:
                m.errors.append(f'{where}: 종속기업 주식 보유분의 처분 칸은 범위 밖(지배기업 직접 보유분은 지분변동 시트, 종속기업 보유분 처분은 미지원)')
            st['hold'].setdefault(j, []).append(x)
    # 소유관계 행이 없는 종속기업: 회사 시트 지분율 = 지배기업 직접 보유
    for s in m.subs:
        if s not in st['hold']:
            c = m.co[s]
            st['hold'][s] = [dict(h=P, j=s, a=c['share'] or 0, v=c['share'] or 0, t=c['acq'], cls='원가', acct=c['inv_acct'],
                                  cost=None, con=None, val='', disp=None, ratio=None, proceeds=0, gain='', row=None, implicit=True)]
    m.st = st
    multi = bool(st['treasury']) or any(len(xs) > 1 or xs[0]['h'] != P for xs in st['hold'].values())
    st['multi'] = multi
    if not multi:
        # 지배기업 직접 보유만: 회사 시트와 다른 칸만 채우거나 대조한다
        for s, xs in st['hold'].items():
            x = xs[0]
            c = m.co[s]
            if x.get('implicit'):
                continue
            if c['share'] in (None, ''):
                c['share'] = x['a']
            elif abs(c['share'] - x['a']) > EPS:
                m.errors.append(f'소유관계 {x["row"]}행 {s}: 지분율 {x["a"]:.4%} 가 회사 시트 지분율 {c["share"]:.4%} 와 다름')
            if x['t'] and c['acq'] is None:
                c['acq'] = x['t']
            elif x['t'] and c['acq'] and x['t'] != c['acq']:
                m.errors.append(f'소유관계 {x["row"]}행 {s}: 취득일 {x["t"]} 이 회사 시트 취득일 {c["acq"]} 과 다름')
            if x['acct'] and not c['inv_acct']:
                c['inv_acct'] = x['acct']
            if x['cost'] is not None and not c['cons']:
                c['cons'] = x['cost']
            if x['cls'] != '원가':
                m.errors.append(f'소유관계 {x["row"]}행 {s}: 지배기업 장부 분류는 회사 시트 투자주식 장부 기준(원가/지분법) 칸으로 입력')
        m.st = None
        return
    _structure(m, st)


def _structure(m, st):
    P = m.parent
    subs = list(m.subs)
    hold = st['hold']
    for s in subs:
        for x in hold[s]:
            if x['t'] is None:
                x['t'] = m.co[s]['acq']
            if x['t'] is None:
                m.errors.append(f'소유관계 {x["h"]} 보유 {s}: 취득일 없음(소유관계 또는 회사 시트)')
                x['t'] = NEG
            if not x['acct']:
                x['acct'] = m.co[s]['inv_acct'] or '종속기업투자'
    # 지배력 판단(의결권 단순합산)과 지배력 획득일
    ctrl = {P: NEG}
    for _ in range(len(subs) + 2):
        changed = False
        for s in subs:
            cands = sorted({max(x['t'], ctrl[x['h']]) for x in hold[s] if x['h'] in ctrl})
            best = None
            for d in cands:
                tot = sum(x['v'] for x in hold[s] if x['h'] in ctrl and max(x['t'], ctrl[x['h']]) <= d)
                if tot > 0.5 + EPS:
                    best = d
                    break
            if best is not None and ctrl.get(s) != best:
                ctrl[s] = best
                changed = True
        if not changed:
            break
    vote = {s: sum(x['v'] for x in hold[s] if x['h'] in ctrl) for s in subs}
    st['vote'] = vote
    for s in subs:
        c = m.co[s]
        if s not in ctrl:
            d0 = c['acq'] or max((x['t'] for x in hold[s]), default=NEG)
            ctrl[s] = d0
            st['v23'].append((f'{s} 지배력 판단: 지배기업과 지배하는 종속기업 의결권 단순합산 {vote[s]:.2%} 이 과반 아님. '
                              '회사 시트 구분(종속)으로 연결, 사실상 지배력 근거 확인', vote[s], False, 'REVIEW'))
        else:
            st['v23'].append((f'{s} 지배력 판단: 의결권 단순합산 {vote[s]:.2%} > 50%(지분율 곱 아님), 지배력 획득일 {ctrl[s].isoformat()}',
                              vote[s], True, 'FAIL'))
        if c['acq'] is None:
            c['acq'] = ctrl[s]
        elif c['acq'] != ctrl[s]:
            m.errors.append(f'회사 {s}: 회사 시트 취득일 {c["acq"].isoformat()} 이 소유관계로 판단한 지배력 획득일 {ctrl[s].isoformat()} 과 다름. '
                            '회사 시트 취득일(연결 취득일)과 취득시 자본·PPA 를 지배력 획득일 기준으로 입력')
    st['ctrl'] = {s: d.isoformat() for s, d in ctrl.items() if s != P}
    for s in subs:
        for x in hold[s]:
            ch = ctrl.get(x['h'])
            x['tau'] = max(x['t'], ch) if ch is not None else None
            if x['tau'] is None:
                x['kind'] = 'out'
            elif x['tau'] == ctrl[s]:
                x['kind'] = 'acq'
            elif x['tau'] < ctrl[s]:
                x['kind'] = 'pre'
                st['reviews'].append((f'{x["h"]} 의 {s} 보유분 {x["a"]:.2%}: 지배력 획득일({ctrl[s].isoformat()}) 전부터 연결실체가 보유. '
                                      '단계취득 재측정 없이 장부 원가로 상계(이전 보유지분 공정가치 확인)', x['a'], 'REVIEW'))
            else:
                x['kind'] = 'post'
                m.errors.append(f'소유관계 {x["h"]} 보유 {s}: 지배력 획득일 {ctrl[s].isoformat()} 이후({x["tau"].isoformat()}) 연결실체 내 보유분 취득은 범위 밖'
                                '(자본거래, KC-STR-020). 지배기업 직접 추가취득은 지분변동 시트로 입력')
            if x['h'] != P and x['cls'] != '원가' and m.co[x['h']]['foreign']:
                m.errors.append(f'소유관계 {x["h"]} 보유 {s}: 해외 보유회사의 공정가치 측정 보유분 평가 환원은 범위 밖')
            if x['h'] == P and x['cls'] != '원가':
                m.errors.append(f'소유관계 {x["h"]} 보유 {s}: 지배기업 장부 분류는 회사 시트 투자주식 장부 기준(원가/지분법) 칸으로 입력')
    # 소유 행렬과 유효지분율
    ix = {s: i for i, s in enumerate(subs)}
    nS = len(subs)
    A = [[0.0] * nS for _ in range(nS)]
    d = [0.0] * nS
    for s in subs:
        for x in hold[s]:
            if x['kind'] == 'out':
                continue
            if x['h'] == P:
                d[ix[s]] += x['a']
            else:
                A[ix[x['h']]][ix[s]] += x['a']
    st['A'] = {subs[i]: {subs[j]: A[i][j] for j in range(nS) if A[i][j]} for i in range(nS)}
    st['d'] = {s: d[ix[s]] for s in subs}
    M = [[(1.0 if i == j else 0.0) - A[j][i] for j in range(nS)] for i in range(nS)]     # (I - A^T)
    e = _solve(M, d) if nS else []
    inv_ok = e is not None
    st['v23'].append(('소유 행렬 (I - A) 가역(유효지분율 해 존재)', 0 if inv_ok else 1, inv_ok, 'FAIL'))
    if not inv_ok:
        e = [d[i] for i in range(nS)]
    for s in subs:
        es = e[ix[s]]
        ns = 1 - d[ix[s]] - sum(A[i][ix[s]] for i in range(nS))
        st['e'][s] = es
        st['n'][s] = ns
        ok = -EPS <= es <= 1 + EPS
        st['v23'].append((f'{s} 유효지분율 {es:.6f} 이 0 이상 1 이하', es, ok, 'FAIL'))
        ok2 = -EPS <= ns <= 1 + EPS
        st['v23'].append((f'{s} 직접 비지배율 {ns:.6f} = 1 - 연결실체 보유분 합 이 0 이상 1 이하', ns, ok2, 'FAIL'))
        ok3 = es <= 1 - ns + EPS
        st['v23'].append((f'{s} 유효지분율 <= 연결실체 보유분 합(1 - 직접 비지배율)', es - (1 - ns), ok3, 'FAIL'))
    # 순환 탐지와 위상 순서(지배기업 주식 보유는 자기주식이므로 행렬에서 빠져 순환이 끊긴다)
    edges = {s: [k for k in subs if A[ix[s]][ix[k]] > 0] for s in subs}
    comps = _scc(subs, edges)
    st['scc'] = [sorted(c, key=subs.index) for c in comps if len(c) > 1]
    for c in st['scc']:
        st['v23'].append((f'종속기업 간 상호보유 순환 {", ".join(c)}: 연립방정식(유효지분율 e = d (I - A)^-1, 귀속 X = (I - A)^-1 NI\')으로 계산',
                          len(c), True, 'INFO'))
    comp_of = {s: i for i, c in enumerate(comps) for s in c}
    order, done = [], set()
    while len(done) < len(comps):
        progressed = False
        for i, c in enumerate(comps):
            if i in done:
                continue
            ups = {comp_of[x['h']] for s in c for x in hold[s] if x['h'] != P and x['h'] in comp_of} - {i}
            if ups <= done:
                order.extend(sorted(c, key=subs.index))
                done.add(i)
                progressed = True
        if not progressed:
            break
    st['order'] = order
    # 최상위 지배기업
    tp_vote = sum(x['v'] for x in st['treasury'])
    st['v23'].append((f'최상위 지배기업 지정: 설정 지배기업 회사코드 {P}', 0, True, 'FAIL'))
    if tp_vote > 0.5 + EPS:
        st['v23'].append((f'최상위 지배기업 {P} 의결권 {tp_vote:.2%} 를 종속기업이 보유(순환 지배). 최상위 지배기업 지정 근거 확인'
                          '(일반기업회계기준 순환구조 판단 기준 원문 미확인, 입력값으로 처리)', tp_vote, False, 'REVIEW'))
    for t in st['treasury']:
        if t['t'] is None:
            t['t'] = ctrl.get(t['h'])
        st['v23'].append((f'{t["h"]} 가 보유한 지배기업 {P} 주식 {t["a"]:.2%}: 자기주식(소유 행렬에서 제외, 순환 단절)', t['a'], True, 'INFO'))
    # 모델에 반영: 종속기업 지분율 = 유효지분율(귀속), 직접 비지배율은 n_dir
    for s in subs:
        c = m.co[s]
        c['share'] = st['e'][s]
        c['nci'] = 1 - st['e'][s]
        c['n_dir'] = st['n'][s]
        acqs = [x for x in hold[s] if x['kind'] in ('acq', 'pre')]
        if acqs:
            c['inv_acct'] = acqs[0]['acct']
        c['inv_accts'] = sorted({x['acct'] for x in acqs})
        c['holders'] = [dict(h=x['h'], a=x['a'], acct=x['acct'], kind=x['kind'], cls=x['cls']) for x in hold[s] if x['kind'] != 'out']
        c['cons_input'] = c['cons']
        if c['ob'] and any(x['h'] != P for x in hold[s]):
            c['ob'] = False
            st['reviews'].append((f'{s} 투자 일시적차이 이연법인세: 간접 보유(보유회사 {", ".join(sorted({x["h"] for x in hold[s] if x["h"] != P}))}) '
                                  '종속기업은 계산하지 않음(보유회사 과세주체 판단 필요)', 0, 'REVIEW'))
    st['subs'] = subs


def meta(m):
    """결과 JSON meta.structure. 다단계가 아니면 None."""
    if not active(m):
        return None
    st = m.st
    tre = [dict(h=t['h'], a=t['a'], cls=t['cls'], acct=t['acct'], C=t.get('C'), b_ctrl=t.get('b_ctrl'),
                disp=t['disp'].isoformat() if t['disp'] else None, ratio=t['ratio'], proceeds=t['proceeds']) for t in st['treasury']]
    return dict(subs=st['subs'], A=st['A'], d=st['d'], e=st['e'], n=st['n'], ctrl=st['ctrl'], vote=st['vote'], order=st['order'],
                scc=st['scc'], v23=st['v23'], treasury=tre, method=st.get('method', 'treasury'),
                holders={s: m.co[s]['holders'] for s in st['subs']}, group_disp=sorted(st.get('group_disp') or ()))


def finalize(m):
    """잔액·PPA 를 읽은 뒤: 보유분 취득원가(공란 자동), 자기주식·평가 보유분 원가, 범위 밖 조합 V01."""
    if not active(m):
        return
    st = m.st
    P = m.parent
    hold = st['hold']

    def first_k(h, tau):
        for k, d in enumerate(m.dates):
            if d >= tau:
                return k
        return None

    def tb_bal(h, acct, tau):
        k = first_k(h, tau)
        if k is None or acct not in m.acc:
            return None
        return m.bal[h][k].get(acct, 0)
    uses = {}
    for s in st['subs']:
        for x in hold[s]:
            uses.setdefault((x['h'], x['acct']), []).append(x)
    for t in st['treasury']:
        uses.setdefault((t['h'], t['acct']), []).append(t)
    for s in st['subs']:
        c = m.co[s]
        acqs = [x for x in hold[s] if x['kind'] in ('acq', 'pre')]
        if len(acqs) == 1 and acqs[0]['cost'] is None and c['cons_input']:
            acqs[0]['cost'] = c['cons_input']
            acqs[0]['cost_src'] = '회사 시트 취득대가'
        for x in acqs:
            if x['cost'] is None and x['cls'] == '원가' and len(uses.get((x['h'], x['acct']), [])) == 1:
                b = tb_bal(x['h'], x['acct'], x['tau'])
                if b:
                    x['cost'] = b
                    x['cost_src'] = '보유회사 잔액'
                    m.assumptions.append(('소유관계', f'{x["h"]} 보유 {s}', f'취득원가 공란, 보유회사 {x["acct"]} 잔액을 원가로 사용', b))
        left = [x for x in acqs if x['cost'] is None]
        given = any(s_(r[0]) == s and len(r) > 8 and s_(r[8]) != '' for r in m.raw.get('회사', []))
        if len(left) == 1 and given:
            left[0]['cost'] = c['cons_input'] - sum(x['cost'] for x in acqs if x is not left[0])
            left[0]['cost_src'] = '회사 시트 취득대가 - 다른 보유분'
            left = []
        elif left and given and abs(c['cons_input'] - sum(x['cost'] for x in acqs if x['cost'] is not None)) <= max(m.tol, 1):
            # 회사 시트 취득대가가 이미 채워진 보유분 합과 같으면(예: 0) 나머지 보유분 원가는 0
            for x in left:
                x['cost'] = 0
                x['cost_src'] = '회사 시트 취득대가 = 다른 보유분 합(나머지 0)'
            m.assumptions.append(('소유관계', s, '보유분 취득원가 공란, 회사 시트 취득대가와 다른 보유분 합이 같아 나머지 보유분 원가 0', 0))
            left = []
        for x in left:
            m.errors.append(f'소유관계 {x["h"]} 보유 {s}: 취득원가 공란이고 자동으로 정할 수 없음(같은 계정 여러 보유분 또는 잔액 없음)')
            x['cost'] = 0
        _nonseq_note(m, st, s, acqs)
        for x in acqs:
            # 비순차 취득(보유회사가 지배력 획득 전 취득한 보유분): 연결 기준 원가 = 최상위 취득일 공정가치(KC-STR-027, 028).
            # 보유회사 장부 원가와의 차이는 보유회사 PPA(투자주식 계정, 비상각)로 입력해야 상계 후 투자주식이 0
            x['cost_cons'] = x['con'] if x['con'] is not None else x['cost']
            if x['con'] is not None and abs(x['con'] - x['cost']) > max(m.tol, 1) and x['h'] != P:
                fvd = sum(it['fvd'] for it in m.ppa.get(x['h'], []) if it['acct'] == x['acct'] and not it['amort'])
                if abs(fvd - (x['con'] - x['cost'])) > max(m.tol, 1):
                    m.errors.append(f'소유관계 {x["h"]} 보유 {s}: 연결 기준 원가 {x["con"]:,.0f} - 취득원가 {x["cost"]:,.0f} 을 보유회사 {x["h"]} PPA '
                                    f'({x["acct"]}, 비상각)로 입력(현재 {fvd:,.0f})')
            elif x['con'] is not None and x['h'] == P and abs(x['con'] - x['cost']) > max(m.tol, 1):
                m.errors.append(f'소유관계 {P} 보유 {s}: 지배기업 직접 보유분의 연결 기준 원가는 취득원가와 같아야 함(단계취득은 지분변동 시트)')
        tot = sum(x['cost_cons'] * (_hold_rate(m, x['h'], s) if x['h'] != P and m.co[x['h']]['foreign'] else 1) for x in acqs)
        if c['cons_input'] and abs(tot - c['cons_input']) > max(m.tol, 1):
            m.errors.append(f'회사 {s}: 회사 시트 취득대가 {c["cons_input"]:,.0f} 이 소유관계 보유분 취득원가 합 {tot:,.0f} 과 다름(공란 또는 합계 입력)')
        c['cons'] = tot
        for x, hh in zip(acqs, c['holders']):
            pass
        hx = {(x['h']): x for x in acqs}
        for hh in c['holders']:
            x = hx.get(hh['h'])
            if x is not None:
                hh['cost'] = x['cost_cons']
                hh['tau'] = x['tau'].isoformat() if x['tau'] else None
        if s in (getattr(m, 'eqm_basis', None) or {}) and m.eqm_basis.get(s) == '지분법' and any(x['h'] != P for x in hold[s]):
            m.errors.append(f'회사 {s}: 투자주식 장부 기준 지분법은 지배기업 단독 직접 보유 종속기업만(종속기업 보유분 지분법 장부는 범위 밖)')
    # 해외 보유회사(중간지배기업)
    for s in st['subs']:
        for x in hold[s]:
            if x['h'] != P and m.co[x['h']]['foreign'] and x['kind'] in ('acq', 'pre'):
                st['reviews'].append((f'{x["h"]}(해외 중간지배기업)의 {s} 투자주식: 보유회사 기능통화 원가를 역사적 환율로 상계하고 기말 환산차이를 되돌림. '
                                      '다단계 환산 순서(KC-FX-020)와 취득일 환율 확인', 0, 'REVIEW'))
    # 지배기업 주식(자기주식)·종속기업 공정가치 보유분
    fvs = [x for s in st['subs'] for x in hold[s] if x['h'] != P and x['cls'] != '원가' and x['kind'] in ('acq', 'pre')]
    for t in st['treasury'] + fvs:
        h = t['h']
        if m.co[h]['foreign']:
            m.errors.append(f'소유관계 {h} 보유 {t["j"]}: 해외 보유회사의 지배기업 주식·공정가치 보유분은 범위 밖')
            continue
        if not t['acct'] and t['j'] == P and not t['cost'] and not t['proceeds']:
            # 장부 금액 없는 지배기업 주식 보유(원가 0): 자기주식 분개 없음, 귀속(전통법 선택 시)에만 쓴다
            t.update(fvd=0, cost=0, b_ctrl=0, C=0)
            m.assumptions.append(('소유관계', f'{h} 보유 {P}', '지배기업 주식 투자주식 계정·취득원가 공란: 장부 금액 0 으로 보고 자기주식 분개 없음', 0))
            continue
        if not t['acct'] or t['acct'] not in m.acc:
            m.errors.append(f'소유관계 {h} 보유 {t["j"]}: 투자주식 계정 {t["acct"] or "(공란)"} 이 잔액 계정에 없음')
            continue
        fvd = sum(it['fvd'] for it in m.ppa.get(h, []) if it['acct'] == t['acct'] and not it['amort'])
        t['fvd'] = fvd
        if t['cost'] is None:
            if t['cls'] == '원가' and len(uses.get((h, t['acct']), [])) == 1:
                b = tb_bal(h, t['acct'], max(t['t'] or NEG, m.co[h]['acq'] or NEG))
                t['cost'] = b or 0
                m.assumptions.append(('소유관계', f'{h} 보유 {t["j"]}', f'취득원가 공란, {t["acct"]} 잔액을 원가로 사용', t['cost']))
            else:
                m.errors.append(f'소유관계 {h} 보유 {t["j"]}: 취득원가 입력 필요(분류 {t["cls"]})')
                t['cost'] = 0
        if t['j'] != P:
            t['b_ctrl'] = t['con'] if t['con'] is not None else t['cost']
            t['C'] = t['b_ctrl']
        elif t['cls'] == '원가':
            t['b_ctrl'] = t['cost']
            t['C'] = t['con'] if t['con'] is not None else t['cost'] + fvd
            if abs(t['C'] - t['cost'] - fvd) > max(m.tol, 1):
                m.errors.append(f'소유관계 {h} 보유 {t["j"]}: 연결 기준 원가 {t["C"]:,.0f} - 취득원가 {t["cost"]:,.0f} 차이는 PPA 공정가치 차액({t["acct"]}, 비상각)으로 입력')
        else:
            t['b_ctrl'] = t['con'] if t['con'] is not None else t['cost']
            t['C'] = t['b_ctrl']
            if fvd:
                m.errors.append(f'소유관계 {h} 보유 {t["j"]}: 공정가치 측정 보유분에 PPA 공정가치 차액 입력 불가(장부가 공정가치)')
        if t['cls'] != '원가':
            va = t['val']
            if not va or va not in m.acc:
                m.errors.append(f'소유관계 {h} 보유 {t["j"]}: 평가손익 계정 {va or "(공란)"} 이 잔액 계정에 없음')
            elif t['cls'] == 'FVOCI' and m.acc[va]['type'] != '자본-OCI누계':
                m.errors.append(f'소유관계 {h} 보유 {t["j"]}: FVOCI 평가손익 계정 {va} 은 자본-OCI누계 유형이어야 함')
            elif t['cls'] == 'FVPL' and m.acc[va]['type'] not in PL:
                m.errors.append(f'소유관계 {h} 보유 {t["j"]}: FVPL 평가손익 계정 {va} 은 수익/비용 유형이어야 함')
        if t['j'] == P:
            if t['tr'] is not None and not (t['disp'] and t['cls'] == 'FVOCI'):
                m.errors.append(f'소유관계 {h} 보유 {P}: 이익잉여금 대체액 칸은 FVOCI 지배기업 주식을 처분했을 때만 입력')
            elif t['disp'] and t['cls'] == 'FVOCI' and t['tr'] is None:
                # FVOCI 처분: 보유회사가 기타포괄손익 누계를 이익잉여금으로 옮겼으면(제1109호 문단 B5.7.1) 그 금액을 연결에서 되돌린다
                st['reviews'].append((f'{h} 보유 {P} 주식(FVOCI) 처분: 이익잉여금 대체액 칸 공란이라 {h} 장부에서 기타포괄손익 누계를 이익잉여금으로 '
                                      '옮기지 않은 것으로 계산. 옮겼다면 소유관계 시트 대체액 칸에 금액을 넣어 주십시오', 0, 'REVIEW'))
            if t['disp'] is None and (t['ratio'] is not None or t['proceeds']):
                m.errors.append(f'소유관계 {h} 보유 {P}: 처분 비율·처분대가는 처분일과 함께 입력')
            if t['ratio'] is not None and not (0 < t['ratio'] <= 1):
                m.errors.append(f'소유관계 {h} 보유 {P}: 처분 비율은 0 초과 1 이하')
            if t['gain'] and t['gain'] not in m.acc:
                m.errors.append(f'소유관계 {h} 보유 {P}: 처분손익 계정 {t["gain"]} 이 잔액 계정에 없음')
    st['fvs'] = fvs
    # 다단계 종속기업의 범위 밖 이벤트. 지배기업 단독 직접 보유이고 다른 회사 주식(종속기업·지배기업 주식·평가 보유분)을
    # 보유하지 않는 종속기업(direct)은 소유 행렬에서 독립이라 지분변동을 종전 지분변동 경로(consol_events)로 처리한다
    holders_x = {t['h'] for t in st['treasury'] + fvs}
    st['direct'] = set()
    for s in st['subs']:
        c = m.co[s]
        deep = any(x['h'] != P for x in hold[s]) or any(s == x['h'] for k in st['subs'] for x in hold[k])
        if not deep and s not in holders_x:
            st['direct'].add(s)
        if s in (getattr(m, 'steps', None) or {}):
            m.errors.append(f'회사 {s}: 소유관계 시트가 있는 실행의 단계취득 이벤트는 범위 밖(보유분별 투자자본상계와 이전 보유지분 재측정 미결합)')
            continue
        if s in (getattr(m, 'events', None) or {}) and not deep and s in holders_x:
            m.errors.append(f'회사 {s}: 지배기업 주식 또는 평가 보유분을 가진 종속기업의 지분변동 이벤트는 범위 밖')
        if not deep:
            continue
        if c['disp']:
            why = group_disposal_why(m, st, s)
            if why:
                m.errors.append(f'회사 {s}: 다단계 지배구조(중간지배기업 또는 간접 보유) 종속기업의 처분은 범위 밖({why})')
            else:
                st.setdefault('group_disp', set()).add(s)
        if s in (getattr(m, 'events', None) or {}):
            m.errors.append(f'회사 {s}: 다단계 지배구조 종속기업의 지분변동·단계취득 이벤트는 범위 밖')


def _below(st, s):
    """s 가 직접·간접 보유한 종속기업(소유관계 행 기준)."""
    out, todo = set(), [s]
    while todo:
        h = todo.pop()
        for k in st['subs']:
            if k not in out and any(x['h'] == h for x in st['hold'][k]):
                out.add(k)
                todo.append(k)
    return out


def group_disposal_why(m, st, s):
    """다단계 종속기업 처분 중 계산하는 경우(M21): 지배기업이 단독 직접 보유한 중간지배기업 h 를 전부 처분하고, h 가 직접·간접 보유한
    종속기업이 모두 같은 날 함께 연결에서 빠지는 경우(종속기업 묶음 전체 처분). 처분 블록마다 연결조정 잔액·처분일 순자산·비지배지분을
    걷으면 묶음 전체 처분이 된다. 이 경우면 '' , 아니면 범위 밖 사유."""
    P = m.parent
    c = m.co[s]
    hold = st['hold']
    top = s
    seen = set()
    while True:
        hs = [x['h'] for x in hold[top]]
        if len(hs) != 1:
            return '여러 회사가 함께 보유'
        if hs[0] == P:
            break
        top = hs[0]
        if top in seen:
            return '상호 보유'
        seen.add(top)
    grp = {top} | _below(st, top)
    d = m.co[top]['disp']
    if d is None or c['disp'] != d:
        return '보유회사와 처분일이 다름'
    for k in grp:
        if m.co[k]['disp'] != d:
            return f'묶음 안 {k} 의 처분일이 다름'
        if m.co[k].get('retained') or (getattr(m, 'losses', None) or {}).get(k):
            return '잔여지분이 남는 처분'
        if any(x['h'] not in grp | {P} for x in hold[k]):
            return f'{k} 를 묶음 밖 회사가 함께 보유'
        if any(x['h'] == P for x in hold[k]) and k != top:
            return f'{k} 를 지배기업이 직접 함께 보유'
    if any(t['h'] in grp for t in st['treasury']) or any(t['h'] in grp for t in st.get('fvs') or []):
        return '묶음 안 회사가 지배기업 주식 또는 평가 보유분을 가짐'
    if any(k in (getattr(m, 'events', None) or {}) for k in grp):
        return '묶음 안 회사에 지분변동 이벤트'
    return ''


def _nonseq_note(m, st, s, acqs):
    """비순차 취득 보유분(중간지배기업 h 가 지배기업 지배 전에 산 s 주식)의 연결 기준 원가 안내(정책 P1, KC-STR-028).

    K-IFRS 제1103호 문단 19⑵는 비지배지분을 식별할 수 있는 순자산 중 비례적 몫으로 측정하고 문단 32 는 영업권을 잔여로 정한다.
    하위 영업권을 중간지배기업 비지배지분에도 나눌지는 기준서가 정하지 않는다(실무 관행 KC-STR-028). 선택은 연결 기준 원가 입력으로
    표현되므로 정책 칸을 따로 두지 않고, 두 방식의 기준값(a x 하위 식별가능 순자산 공정가치)을 검토 항목으로 낸다."""
    P = m.parent
    c = m.co[s]
    for x in acqs:
        if x['h'] == P or not x.get('tau') or not x['t'] or x['t'] >= x['tau'] or x['kind'] != 'acq' or c['foreign']:
            continue
        N = -sum(m.acq_eq.get(s, {}).values()) + sum(it['fvd'] * (1 - (it['tax'] or 0)) for it in m.ppa.get(s, []))
        base = r0(x['a'] * N)
        head = f'{x["h"]} 보유 {s} {x["a"]:.2%}(비순차 취득, {x["h"]} 지배 전 {x["t"].isoformat()} 취득): '
        tail = (f'식별가능 순자산 비례 몫만 보는 방식(제1103호 문단 19⑵ 문언)은 {base:,.0f}, 하위 영업권을 {x["h"]} 비지배지분에도 나누는 방식'
                '(KC-STR-028)은 이 금액 + 하위 사업 배분 영업권. 기준서가 정하지 않는 선택이라 근거를 조서에 남겨 주십시오')
        if x['con'] is None:
            st['reviews'].append((head + f'연결 기준 원가 칸이 비어 {x["h"]} 장부 원가로 상계합니다. 지배력 획득일 공정가치 기준 금액을 넣어 주십시오. ' + tail,
                                  base, 'REVIEW'))
        else:
            st['reviews'].append((head + f'연결 기준 원가 {x["con"]:,.0f}(식별가능 순자산 비례 몫과 차이 {x["con"] - base:,.0f}). ' + tail, base, 'INFO'))


def setup(m):
    """정책이 정해진 뒤: 자기주식 계정, 전통법 선택 판정."""
    if not active(m):
        return
    import consol_policy
    st = m.st
    st['method'] = consol_policy.mutual_method(m.policy)
    if st['treasury']:
        m.ensure(TS_ACCT[0], '자본-기타', TS_ACCT[1])
        for a, disc in consol_policy.treasury_disposal_accounts(m.policy):
            m.ensure(a, '자본-기타', disc)
    if st['method'] == 'simultaneous' and st['treasury'] and (getattr(m, 'events', None) or {}):
        m.errors.append('지분변동 이벤트와 상호보유 귀속 정책 simultaneous(전통법) 동시 사용은 범위 밖(지배기업 직접 지분율이 기간 중 바뀜)')
    if st['method'] == 'simultaneous':
        if st['treasury']:
            m.policy.review.append(('REVIEW', consol_policy.PARAM_MUTUAL, '종속기업 보유 지배기업 주식 귀속 = simultaneous(전통적 연립방정식): '
                                    '당기순이익의 지배·비지배 귀속만 연립방정식 해로 바꿈. 재무상태표는 자기주식법(K-IFRS 제1032호 문단 33, '
                                    '일반기업회계기준 제4장 문단 실4.16)으로 표시. 기준서는 자기주식 처리. 선택 근거 검토'))
        else:
            m.policy.review.append(('INFO', consol_policy.PARAM_MUTUAL, 'simultaneous 선택이나 종속기업 보유 지배기업 주식 없음(쓰지 않음)'))


# ------------------------------------------------------------------ 기간 계산 보조
def div_rows(m, k, payer):
    return [d for d in m.div[k] if d['payer'] == payer]


def div_total(m, k, payer):
    """지급회사 배당 총액. 다단계 구조에서는 수취회사별 행에 같은 총액을 반복하므로 최댓값, 아니면 종전대로 합계."""
    rows = div_rows(m, k, payer)
    if not rows:
        return 0
    if active(m):
        return max(d['total'] for d in rows)
    return sum(d['total'] for d in rows)


def _group(P, x):
    m = P.m
    return x == m.parent or x in P.scope


def pre_period(P):
    """블록 계산 전: 연결실체 내 배당 수취(보유회사 조정 순이익에서 뺀다), 자기주식·평가 보유분 계획.
    지분율 50% 이하 종속기업 지배력 판단 근거 점검(consol_model._control_review)은 다단계가 아니어도 싣는다."""
    m = P.m
    for s in P.scope[1:]:
        P.checks.extend((getattr(m, 'ctrl_checks', None) or {}).get(s, ()))
    if not active(m):
        return
    k = P.k
    P.div_in = {}
    P.div_pairs = []
    for payer in dict.fromkeys(d['payer'] for d in m.div[k]):
        if not _group(P, payer):
            continue
        rows = div_rows(m, k, payer)
        tots = {d['total'] for d in rows}
        if len(tots) > 1:
            m.errors.append(f'배당: {payer} 기준일{k + 1} 수취회사별 행의 지급 총액이 다름({", ".join(f"{t:,.0f}" for t in sorted(tots))})')
        for d in rows:
            if d['recv'] in m.co and _group(P, d['recv']) and d['parent']:
                if d['recv'] != m.parent:
                    P.div_in[d['recv']] = P.div_in.get(d['recv'], 0) + d['parent']
                P.div_pairs.append((payer, d['recv'], d['parent'], d['acct']))
    P.ts_plan = {}
    for t in m.st['treasury'] + m.st['fvs']:
        x = _plan(P, t)
        if x:
            P.ts_plan[(t['h'], t['j'])] = x


def _plan(P, t):
    """지배기업 주식(자기주식)·공정가치 보유분의 기준일 금액. 국내 보유회사만(finalize 가 해외는 V01)."""
    m = P.m
    h = t['h']
    if h not in P.scope or m.co[h]['foreign'] or not t['acct'] or t['acct'] not in m.acc:
        return None
    start = max(t['t'] or NEG, m.co[h]['acq'] or NEG)
    if start > P.d:
        return None
    k = P.k
    b = m.bal[h][k]
    B = b.get(t['acct'], 0)
    treas = t['j'] == m.parent
    disp = t['disp'] if (treas and t['disp'] and t['disp'] <= P.d) else None
    r = (t['ratio'] if t['ratio'] is not None else 1.0) if disp else 0.0
    X = t['proceeds'] if disp else 0.0
    disp_cur = bool(disp and disp >= P.F)
    E_tot = B + X - t['b_ctrl']
    pl_val = -b.get(t['val'], 0) if (t['cls'] == 'FVPL' and t['val'] in m.acc and m.acc[t['val']]['type'] in PL) else 0
    pl_gain = -b.get(t['gain'], 0) if (treas and t['gain'] and t['gain'] in m.acc and m.acc[t['gain']]['type'] in PL) else 0
    g_oci = 0
    if t['cls'] == 'FVOCI' and t['val'] in m.acc:
        V = b.get(t['val'], 0)
        if m.co[h]['acq'] >= P.F:
            Vo = m.acq_eq.get(h, {}).get(t['val'], 0)
        else:
            sth = (P.st or {}).get('subs', {}).get(h)
            Vo = sth['eq_fc'].get(t['val'], 0) if sth else V      # 재구성: 당기 OCI 변동 0 가정(재구성 개시분개와 같은 가정)
        g_oci = -(V - Vo)
    # FVOCI 처분 때 보유회사가 기타포괄손익 누계를 이익잉여금으로 옮긴 금액(제1109호 문단 B5.7.1): 장부 평가손익 누계의 일부가 이익잉여금에 있다
    T = (t.get('tr') or 0.0) if (treas and disp and t['cls'] == 'FVOCI') else 0.0
    T_cur = T if disp_cur else 0.0
    T_open = T - T_cur
    cur = pl_val + pl_gain + g_oci + T_cur
    R_open = E_tot - cur
    new = start >= P.F
    return dict(B=B, X=X, r=r, f=1 - r, disp_cur=disp_cur, E=E_tot, pl_val=pl_val, pl_gain=pl_gain, g_oci=g_oci, R_open=R_open,
                new=new, treas=treas, C=t['C'], fvd=t.get('fvd', 0), Gc=(X - t['C'] * r) if treas else 0, start=start,
                T_cur=T_cur, T_open=T_open)


def excl(m, P, s, reconstruct=False):
    """종속기업 s 의 비지배 배분에서 뺄 금액(자기주식·공정가치 보유분 평가·처분손익). dict(ni, oci={계정}, re_open)."""
    if not active(m):
        return None
    plan = getattr(P, 'ts_plan', None)
    if plan is None:
        # 재구성(reconstruct) 가상 기간: 본 기간의 계획을 아직 만들지 않았으면 직접 계산
        Q = type('Q', (), {})()
        Q.m, Q.k, Q.d, Q.F, Q.st, Q.scope = m, P.k, m.dates[P.k], m.fy_start[P.k], None, [m.parent] + list(m.subs)
        plan = {}
        for t in m.st['treasury'] + m.st['fvs']:
            x = _plan(Q, t)
            if x:
                plan[(t['h'], t['j'])] = x
    out = dict(ni=0, oci=set(), re_open=0, re_tr=0)
    for t in m.st['treasury'] + m.st['fvs']:
        if t['h'] != s:
            continue
        x = plan.get((s, t['j']))
        if not x:
            continue
        out['ni'] += x['pl_val'] + x['pl_gain']
        if t['cls'] == 'FVOCI':
            out['oci'].add(t['val'])
            out['re_tr'] += x['T_cur']           # 당기 이익잉여금 대체(이익잉여금 직접 변동에서 뺀다, 비지배 배분 밖)
            out['re_open'] += x['T_open']        # 전기 이전 대체(재구성 이익잉여금 누적 변동에서 뺀다)
        else:
            out['re_open'] += x['R_open']
    return out


def ni_extra(P, s):
    """종속기업 s 조정 순이익에서 뺄 연결실체 내 수취 배당과 자기주식·평가 보유분 당기 손익."""
    m = P.m
    if not active(m):
        return 0
    x = getattr(P, 'div_in', {}).get(s, 0)
    ex = excl(m, P, s)
    return x + (ex['ni'] if ex else 0)


# ------------------------------------------------------------------ 분개
def _hold_rate(m, h, s, note=False):
    """해외 보유회사 h 의 s 투자주식 원가(기능통화)를 표시통화로 바꾸는 취득일 환율."""
    c = m.co[s]
    if m.co[s]['ccy'] == m.co[h]['ccy']:
        return n_(c['acq_rate']) or 1.0
    if m.co[h]['acq'] == c['acq']:
        return n_(m.co[h]['acq_rate']) or 1.0
    rate = m.rate(h, 0, 'close')
    if note:
        m.assumptions.append(('환율', f'{h} 보유 {s}', '해외 보유회사 투자주식 취득일 환율 미상, 첫 기준일 기말환율 가정', rate))
    return rate


def acquisition_lines(P, s, lines):
    """투자자본상계의 보유회사별 투자주식 제거 줄. 다단계가 아니면 False(호출자가 종전 한 줄)."""
    m = P.m
    if not active(m):
        return False
    c = m.co[s]
    for hh in c['holders']:
        if hh['kind'] not in ('acq', 'pre'):
            continue
        cost = hh.get('cost') or 0
        h = hh['h']
        if h != m.parent and m.co[h]['foreign']:
            x = r0(cost * _hold_rate(m, h, s, note=True))
        else:
            x = r0(cost)
        P.led[s].setdefault('inv_hist', {})[h] = x
        lines.append((hh['acct'], -x, f'{h} 보유 투자주식 제거(지분율 {hh["a"]:.2%})'))
    return True


def goodwill_split(P, s, fv_net_krw, gw):
    """보유분별 영업권과 영업권 비지배 비율 γ(보유회사 비지배를 통한 간접 몫)."""
    m = P.m
    if not active(m):
        return
    c = m.co[s]
    L = P.led[s]
    parts = {}
    for hh in c['holders']:
        if hh['kind'] not in ('acq', 'pre'):
            continue
        parts[hh['h']] = parts.get(hh['h'], 0) + (L.get('inv_hist') or {}).get(hh['h'], 0) - hh['a'] * fv_net_krw
    L['gw_parts'] = parts
    if s in (m.st.get('direct') or ()) and s in (getattr(m, 'events', None) or {}):
        return      # 직접 보유 종속기업 지분변동: 비지배 영업권(일부처분 nci_transfer)은 종전 지분변동 경로 그대로
    L['gw_mt'] = True
    if gw > 0:
        g = sum((1 - (1.0 if h == m.parent else m.st['e'][h])) * v for h, v in parts.items()) / gw
        g = max(0.0, min(1.0, g))
        if g > EPS:
            L['gw_nci'] = g


def dividends(P, s, sec, tag, memo):
    """다단계 구조의 종속기업 배당 제거. 반환 (D, Dp) 또는 None(다단계 아님)."""
    m = P.m
    if not active(m):
        return None
    c = m.co[s]
    rows = div_rows(m, P.k, s)
    if not rows:
        return 0, 0
    D = div_total(m, P.k, s)
    grp = [d for d in rows if d['recv'] in m.co and _group(P, d['recv'])]
    Dp = sum(d['parent'] for d in grp)
    by_acct = {}
    for d in grp:
        if not d['parent']:
            continue
        if not d['acct']:
            m.errors.append(f'배당: {s} 지급 {d["recv"]} 수취 배당금수익 계정 공란')
            continue
        by_acct.setdefault(d['acct'], []).append(d)
    for a, ds in by_acct.items():
        amt = sum(d['parent'] for d in ds)
        P.add(s, sec, '배당', memo, a, r0(amt), '연결실체 내 수취 배당금수익 제거(' + ', '.join(f'{d["recv"]} {d["parent"]:,.0f}' for d in ds) + ')',
              tag=tag, cf=m.cfname.get('배당금수익 조정'))
    nd_dir = c['n_dir']
    nd = r0(nd_dir * D)
    ev_cur = [e for e in (getattr(m, 'events', None) or {}).get(s, []) if P.F <= e['date'] <= P.d and e['type'] != 'NOOP']
    if s in (m.st.get('direct') or ()) and ev_cur and any(d.get('date') for d in rows):
        # 직접 보유 종속기업의 지분변동 이벤트 연도: 배당일 지분율로 비지배 몫(consol_entries.dividends 와 같은 규칙)
        import consol_events
        uniq = {(d.get('date'), d['total']) for d in rows}
        nd = sum(r0((1 - consol_events.share_at(m, s, t_, 1 - nd_dir) if t_ else nd_dir) * v_) for t_, v_ in uniq)
    wt = r0(D - Dp) - nd
    if abs(wt) <= max(m.tol, 1):
        nd, wt = r0(D - Dp), 0
    P.add(s, sec, '배당', memo, m.A['NCI'], nd, f'비지배주주 배당(직접 비지배율 {nd_dir:.2%})', tag=tag, nci='DIV')
    if wt:
        import consol_policy
        names = consol_policy.eqtx_accounts(m.policy)
        a, disc = names[0] if (len(names) == 1 or wt < 0) else names[-1]
        m.ensure(a, '자본-기타', disc)
        P.add(s, sec, '배당', memo, a, wt, '불균등배당 부의 이전(지배 귀속 자본)', tag=tag, eqtx='DIV')
        P.checks.append((f'{s} 불균등배당: 연결실체 수취액과 (1 - 직접 비지배율) x 지급총액 차이 {wt:,.0f} 을 지배기업 소유주 자본으로 처리. 배당 결의 확인',
                         wt, 'REVIEW'))
    P.add(s, sec, '배당', memo, m.A['RE'], -r0(D), '종속기업 이익잉여금 감소 환원', tag=tag)
    P.info[s]['div_recv'] = {d['recv']: d['parent'] for d in grp if d['parent']}
    return D, Dp


def treasury_and_valuation(P):
    """지배기업 주식(자기주식)과 종속기업이 공정가치로 측정한 종속기업 주식의 평가 환원. 매 기준일 누계로 다시 만든다(개시 = 기초 누계, 당기 = 변동).
    블록 구분(개시·당기)마다 투자주식 줄을 대차 차액으로 둔다(반올림 끝전 흡수)."""
    m = P.m
    if not active(m):
        return
    RE = m.A['RE']
    for t in m.st['treasury'] + m.st['fvs']:
        x = getattr(P, 'ts_plan', {}).get((t['h'], t['j']))
        if not x:
            continue
        S = t['h']
        e = 1.0 if S == m.parent else m.st['e'][S]
        kind = TS_KIND if x['treas'] else VAL_KIND
        memo = (f'{S} 보유 지배기업 주식 {t["a"]:.2%}: 자기주식(연결 원가 {x["C"]:,.0f})' if x['treas']
                else f'{S} 보유 {t["j"]} 주식({t["cls"]}) 공정가치 평가 환원(지배력 획득일 장부 {t["b_ctrl"]:,.0f})')
        eff_acct = t['val'] if t['cls'] == 'FVOCI' else RE
        disp_open = bool(x['X']) and not x['disp_cur']
        L = {'개시': [], '당기': []}

        def put(sec, a, v, sub, **kw):
            v = r0(v)
            if v:
                L[sec].append((a, v, sub, kw))
        f_open = x['f'] if disp_open else 1.0
        if not x['new']:
            X_open = x['X'] if disp_open else 0.0
            if x['treas']:
                put('개시', TS_ACCT[0], x['C'] * f_open, '자기주식(연결 원가 x 보유 비율)')
                for ln in _gain_lines(P, S, '개시', (X_open - x['C'] * (1 - f_open)), e):
                    L['개시'].append(ln)
            put('개시', eff_acct, x['R_open'] - x['T_open'], '보유회사 장부 평가·처분손익 기초 누계 제거')
            put('개시', RE, x['T_open'], '보유회사 장부 기타포괄손익 누계의 이익잉여금 대체(전기 이전) 제거')
        elif x['R_open']:
            if abs(x['R_open']) > max(m.tol, 1):
                P.checks.append((f'{S} 보유 {t["j"]} 주식: 당기 시작 보유분인데 장부 평가·처분손익이 평가·처분 계정 밖에 {x["R_open"]:,.0f} 있음(이익잉여금에서 제거)',
                                 x['R_open'], 'REVIEW'))
            put('당기', RE, x['R_open'], '보유회사 장부 평가·처분손익(계정 밖) 제거')
        if x['treas']:
            put('당기', TS_ACCT[0], x['C'] * x['f'] - (0 if x['new'] else x['C'] * f_open), '자기주식 변동(처분분 감소)')
        put('당기', t['val'], x['pl_val'], '보유회사 장부 평가손익 제거')
        put('당기', t['gain'], x['pl_gain'], '보유회사 장부 처분손익 제거')
        put('당기', t['val'], x['g_oci'], '보유회사 장부 기타포괄손익(평가) 제거', oci='TS')
        put('당기', RE, x['T_cur'], '보유회사 장부 기타포괄손익 누계의 이익잉여금 대체 제거')
        if x['treas'] and x['disp_cur']:
            for ln in _gain_lines(P, S, '당기', x['Gc'], e):
                L['당기'].append(ln)
        for sec in ('개시', '당기'):
            plug = -sum(v for _, v, _, _ in L[sec])
            if plug:
                L[sec].append((t['acct'], plug, '보유회사 장부 투자주식(' + ('기초' if sec == '개시' else '변동') + ', 대차 차액)', {}))
            for a, v, sub, kw in L[sec]:
                P.add(S, sec, kind, memo, a, v, sub, tag=P.fy if sec == '당기' else f'개시 {P.fy}', **kw)
        if x['treas'] and x['X']:
            P.checks.append((f'{S} 지배기업 주식 처분: 처분대가 {x["X"]:,.0f} - 연결 원가 {x["C"] * x["r"]:,.0f} = {x["Gc"]:,.0f} 을 자본으로'
                             f'(지배 {e:.2%}, 비지배 {1 - e:.2%}). 당기손익 아님(K-IFRS 제1032호 문단 33, 일반기업회계기준 제15장 문단 15.9)',
                             x['Gc'], 'INFO'))


def _gain_lines(P, S, sec, G, e):
    """자기주식 처분 차액 G(이익 +)를 자본(지배 e)과 비지배지분(1 - e)으로. 일반기업회계기준 손실은 처분이익 잔액과 상계 후 자본조정.
    반환 [(계정, 부호 금액, 보조메모, kw)]"""
    m = P.m
    G = r0(G)
    if not G:
        return []
    import consol_policy
    accts = consol_policy.treasury_disposal_accounts(m.policy)
    own = r0(G * e)
    nci = G - own
    out = []
    if nci:
        out.append((m.A['NCI'], -nci, f'처분 차액 비지배 몫 {1 - e:.2%}', dict(nci=('TS' if sec == '당기' else 'OPEN'))))
    if len(accts) == 1 or own >= 0:
        if own:
            out.append((accts[0][0], -own, '자기주식 처분 차액(지배 몫)', {}))
        return out
    gain_a, loss_a = accts[0][0], accts[1][0]
    avail = -m.bal[m.parent][P.k].get(gain_a, 0)
    use = min(max(avail, 0), -own)
    if use:
        out.append((gain_a, use, '자기주식 처분손실을 처분이익 잔액과 상계(제15장 문단 15.9)', {}))
        P.checks.append((f'{S} 지배기업 주식 처분손실 {own:,.0f}: 지배기업 장부 {gain_a} 잔액 {avail:,.0f} 과 먼저 상계. 상계 순서 확인', use, 'REVIEW'))
    out.append((loss_a, -own - use, '자기주식 처분손실(자본조정)', {}))
    return out


def parent_dividends(P):
    """지배기업이 종속기업(자기주식 보유)에 지급한 배당: 종속기업 배당금수익 제거, 지배기업 이익잉여금(배당) 환원."""
    m = P.m
    if not active(m):
        return
    for payer, recv, amt, acct in getattr(P, 'div_pairs', []):
        if payer != m.parent or recv == m.parent:
            continue
        if not acct:
            m.errors.append(f'배당: {payer} 지급 {recv} 수취 배당금수익 계정 공란')
            continue
        memo = f'{payer} 배당 중 {recv} 수취분(자기주식 배당) 제거'
        P.add(recv, '당기', '배당', memo, acct, r0(amt), f'{recv} 배당금수익 제거', tag=P.fy, cf=m.cfname.get('배당금수익 조정'))
        P.add(recv, '당기', '배당', memo, m.A['RE'], -r0(amt), '지배기업 배당 중 연결실체 내 지급분 환원', tag=P.fy)


def fx_holder(P):
    """해외 중간지배기업이 보유한 종속기업 투자주식: 상계는 역사적 원가, 보유회사 환산(마감환율) 차이를 되돌린다(KC-FX-020).
    보유회사 환산차이의 비지배 몫(1 - e_h)은 nci_current 가 이미 배분했으므로 같은 비율로 되돌린다."""
    m = P.m
    if not active(m):
        return
    for s in P.scope[1:]:
        c = m.co[s]
        L = P.led[s]
        for hh in c['holders']:
            h = hh['h']
            if h == m.parent or not m.co[h]['foreign'] or hh['kind'] not in ('acq', 'pre') or h not in P.scope:
                continue
            now = P.tr[h]['krw'].get(hh['acct'], 0)
            hist = (L.get('inv_hist') or {}).get(h, 0)
            book = L.setdefault('inv_fx', {}).get(h, 0)
            dlt = now - hist - book
            if not dlt:
                continue
            e = m.st['e'][h]
            memo = f'{h}(해외) 보유 {s} 투자주식 환산차이 환원'
            P.add(s, '당기', FXH_KIND, memo, hh['acct'], -dlt, '마감환율 환산액 - 역사적 원가', tag=P.fy)
            y = r0(dlt * (1 - e))
            P.add(s, '당기', FXH_KIND, memo, m.A['CTA'], dlt - y, f'보유회사 환산차이 지배 몫 {e:.2%}', tag=P.fy, oci='SUB')
            if y:
                P.add(s, '당기', FXH_KIND, memo, m.A['NCI'], y, f'보유회사 환산차이 비지배 몫 {1 - e:.2%}', tag=P.fy, nci='OCI')
            L['inv_fx'][h] = book + dlt


def holder_fx_expected(m, P):
    """V09 원천: 해외 보유회사 투자주식 환산차이 지배 몫 = e_h x (보유회사 마감환율 환산액 - 역사적 원가). [(종속기업, 보유회사, 금액)]"""
    if not active(m):
        return []
    out = []
    for s in P.scope[1:]:
        L = P.led[s]
        for hh in m.co[s]['holders']:
            h = hh['h']
            if h == m.parent or not m.co[h]['foreign'] or hh['kind'] not in ('acq', 'pre') or h not in P.scope:
                continue
            d = P.tr[h]['krw'].get(hh['acct'], 0) - (L.get('inv_hist') or {}).get(h, 0)
            out.append((s, h, r0(m.st['e'][h] * d)))
    return out


def _x_solve(m, u, with_parent=None):
    """귀속 X = u + A X (종속기업 간), with_parent=(b, uP) 면 지배기업 열 포함 전통법. 반환 (X dict, XP)."""
    st = m.st
    subs = st['subs']
    P = m.parent
    nodes = ([P] if with_parent else []) + subs
    ix = {s: i for i, s in enumerate(nodes)}
    n = len(nodes)
    M = [[1.0 if i == j else 0.0 for j in range(n)] for i in range(n)]
    rhs = [0.0] * n
    for s in subs:
        rhs[ix[s]] = u.get(s, 0)
        for k_, a in st['A'].get(s, {}).items():
            M[ix[s]][ix[k_]] -= a
    if with_parent:
        b, uP = with_parent
        rhs[ix[P]] = uP
        for s in subs:
            if st['d'].get(s):
                M[ix[P]][ix[s]] -= st['d'][s]
        for s, bs in b.items():
            M[ix[s]][ix[P]] -= bs
    X = _solve(M, rhs)
    if X is None:
        return None, None
    return {s: X[ix[s]] for s in subs}, (X[ix[P]] if with_parent else None)


def simultaneous(P, ni_cons):
    """정책 simultaneous: 당기순이익 귀속을 전통적 연립방정식 해로 바꾼다(차이 = 지배 <-> 비지배)."""
    m = P.m
    if not active(m) or m.st.get('method') != 'simultaneous' or not m.st['treasury']:
        return
    b = {}
    for t in m.st['treasury']:
        if t['h'] in P.scope:
            b[t['h']] = b.get(t['h'], 0) + t['a']
    if not b:
        return
    u = _u(P)
    uP = ni_cons - sum(u.values())
    Xt, _ = _x_solve(m, u)
    Xs, XP = _x_solve(m, u, with_parent=(b, uP))
    if Xt is None or Xs is None:
        P.checks.append(('전통법 연립방정식 해 없음(특이 행렬), 자기주식법 귀속 유지', 0, 'REVIEW'))
        return
    nci_t = sum(m.st['n'][s] * Xt[s] for s in u)
    nci_s = sum(m.st['n'][s] * Xs[s] for s in u)
    dl = r0(nci_s - nci_t)
    blk = sorted(b)[0]
    P.mt_sim = dict(b=b, uP=uP, XP=XP, X=Xs, own=(1 - sum(b.values())) * XP, nci=nci_s, delta=dl)
    if dl:
        memo = '종속기업 보유 지배기업 주식 전통법(연립방정식) 당기순이익 귀속 조정'
        P.add(blk, '당기', SIM_KIND, memo, m.A['RE'], dl, f'지배 귀속 (1 - Σb) X_P = {(1 - sum(b.values())) * XP:,.0f}', tag=P.fy)
        P.add(blk, '당기', SIM_KIND, memo, m.A['NCI'], -dl, f'비지배 귀속 Σ n X = {nci_s:,.0f}', tag=P.fy, nci='NI')
    P.checks.append((f'상호보유 귀속 정책 simultaneous: 지배 {(1 - sum(b.values())) * XP:,.0f}, 비지배 {nci_s:,.0f}(자기주식법 대비 비지배 {dl:+,.0f})',
                     dl, 'REVIEW'))


def ni_consolidated(P):
    """연결 당기순이익(지배 + 비지배): 회사별 환산 순이익 + 조정분개 손익(개시 제외)."""
    m = P.m
    ni = sum(P.tr[c]['ni'] for c in P.scope if c in P.tr)
    ni -= sum(e['amt'] for e in P.E if e['sec'] != '개시' and e['acct'] in m.acc and m.acc[e['acct']]['type'] in PL)
    return ni


def _u(P):
    """종속기업별 귀속 원천 u_j = 조정 순이익 + 보유분 영업권 변동 몫(상각 등, 보유회사 귀속)."""
    m = P.m
    u = {}
    for s in P.scope[1:]:
        if 'disp' in P.info[s]:
            continue
        u[s] = u.get(s, 0) + P.info[s].get('ni_adj', 0)
    for s in P.scope[1:]:
        L = P.led[s]
        am = -sum(e['amt'] for e in P.E if e['blk'] == s and e['kind'] == '영업권상각' and e['acct'] == m.A['GW'] and e['sec'] == '당기')
        parts = L.get('gw_parts') or {}
        G = sum(parts.values())
        if am and G > 0:
            for h, v in parts.items():
                if h != m.parent:
                    u[h] = u.get(h, 0) - am * v / G
    return u


def finish(P):
    """기간 끝: 검토 항목과 V24 원천(결과 JSON mt)."""
    m = P.m
    if not active(m):
        return
    for msg, v, lvl in m.st['reviews']:
        P.checks.append((msg, v, lvl))
    A = m.A
    mt = dict(subs={}, treasury=[])
    hold_fx = {}
    for s in P.scope[1:]:
        for h, v in (P.led[s].get('inv_fx') or {}).items():
            hold_fx[h] = hold_fx.get(h, 0) + v          # 해외 보유회사 h 의 투자주식 환산차이 환원 누계(Y_h 에서 뺀다)
    for s in P.scope[1:]:
        if 'disp' in P.info[s]:
            continue
        c = m.co[s]
        T = P.tr[s]
        L = P.led[s]
        na = sum(v for a, v in T['krw'].items() if (m.acc[a]['type'] if a in m.acc else '자산') in ('자산', '부채'))
        fvd = sum(L['fvd_book']) + sum(L['acc_book']) + L['dtl_book']
        acq = P.info[s].get('acq') or {}
        y0 = (st_y0 := L.get('y0'))
        if y0 is None:
            y0 = r0(acq.get('fv_net_fc', 0) * acq.get('rate', c['acq_rate'])) if acq else None
            L['y0'] = y0
        G = sum((L.get('gw_parts') or {}).values())
        gwd = L['gw_book'] - r0(G) if L.get('gw_parts') else 0
        am = -sum(e['amt'] for e in P.E if e['blk'] == s and e['kind'] == '영업권상각' and e['acct'] == A['GW'] and e['sec'] == '당기')
        inv_fx = hold_fx.get(s, 0)
        mt['subs'][s] = dict(na=na, fvd=fvd, up=P.up_bal.get(s, 0), y0=y0, gw_parts=L.get('gw_parts') or {}, gw_book=L['gw_book'],
                             gwd=gwd, gw_amort=am, ni_adj=P.info[s].get('ni_adj', 0), inv_fx=inv_fx,
                             cost=dict(L.get('inv_hist') or {}))
        if c.get('ev_direct') and s in (getattr(P, 'ev', None) or {}):
            # 직접 보유 종속기업 지분변동: 기간 비지배율이 시트 지분율과 다르다(V24 귀속은 가중 비지배율, V07 은 기말 비지배율)
            ev = P.info[s].get('ev') or {}
            mt['subs'][s].update(n_end=c['nci'], n_eff=ev.get('n_eff', c['nci']), gw_nci=L.get('gw_nci', 0.0))
    for t in m.st['treasury'] + m.st['fvs']:
        x = getattr(P, 'ts_plan', {}).get((t['h'], t['j']))
        if x:
            mt['treasury'].append(dict(h=t['h'], j=t['j'], treas=x['treas'], adj=(x['B'] + x['fvd'] - x['C'] * x['f']) if x['treas'] else (x['B'] - t['b_ctrl']),
                                       C_rem=x['C'] * x['f'] if x['treas'] else 0))
    pt = P.tr[m.parent]
    mt['parent_na'] = sum(v for a, v in pt['krw'].items() if (m.acc[a]['type'] if a in m.acc else '자산') in ('자산', '부채'))
    mt['up_parent'] = P.up_bal.get(m.parent, 0)
    mt['kinds'] = sorted({e['kind'] for e in P.E})
    if getattr(P, 'mt_sim', None):
        mt['sim'] = P.mt_sim
    P.mt = mt


def nci_expected(m, P):
    """다단계 비지배지분 독립 재계산: Y_j = 순자산 + FV차액 - 상향 미실현 - 평가 보유분 환원 + 보유분 영업권 변동 몫 + Σ_k a_jk (Y_k - Y_k0),
    비지배 = Σ n_j Y_j (KC-STR-005). 상호보유는 연립방정식."""
    st = m.st
    mt = getattr(P, 'mt', None) or {}
    S = mt.get('subs') or {}
    z = {}
    for s, x in S.items():
        z[s] = x['na'] + x['fvd'] - x['up'] - x['inv_fx']
    for t in mt.get('treasury', []):
        if t['h'] in z:
            z[t['h']] -= t['adj']
    for s, x in S.items():
        G = sum(x['gw_parts'].values())
        if G > 0 and x['gwd']:
            for h, v in x['gw_parts'].items():
                if h in z:
                    z[h] += x['gwd'] * v / G
    rhs = {}
    for s in S:
        rhs[s] = z[s] - sum(a * (S[k]['y0'] or 0) for k, a in st['A'].get(s, {}).items() if k in S)
    Y, _ = _x_solve(m, rhs)
    out = {}
    if Y is None:
        return {s: 0 for s in S}
    for s in S:
        if 'n_end' in S[s]:
            out[s] = r0(S[s]['n_end'] * Y[s]) + r0(S[s]['gw_nci'] * S[s]['gw_book'])
        else:
            out[s] = r0(st['n'][s] * Y[s])
    P.mt['Y'] = Y
    return out
