# -*- coding: utf-8 -*-
"""독립 손계산(엔진 결함 보완 회귀 사례): 수기조정 비지배 배분, 종속기업 기초 이익잉여금 차이 당기손익, 지분율 변동 증자 신주발행비,
단계취득 별도 장부 대체손익, 지배력 상실 연도 잔여지분 지분법.

엔진 모듈을 import 하지 않는다. 입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값}.
범위: 지배기업 P 와 종속기업 하나(국내, 세율 0, 잔액 마감전, PPA 없음, 내부거래 없음). 범위 밖이면 ValueError.

공통 기호  n = 1 - p, NI_X = 회사 X 수익 - 비용, Eq_S = 종속기업 자본 계정 합 + NI_S(마감전), 영업권 = 취득대가 - p x 취득일 순자산
  수기조정 Y(종속기업 블록, 손익 계정): adj_k = 대변 - 차변(손익 계정). 기초 차이(회사 시트 22번째 칸 당기손익):
  adj_k += 당기 기초 이익잉여금 - (전기 기초 이익잉여금 + 전기 NI_S).
  연결순이익 = NI_P + NI_S + adj, 비지배귀속 = n x (NI_S + adj), 비지배지분 = n x (Eq_S + 수기조정 Y 누계)
  연결 이익잉여금 = 지배 이익잉여금(마감 후) + p x (종속 이익잉여금 마감 후 - 취득일 이익잉여금 + 수기조정 Y 누계)
  지분율 변동 증자(이벤트일 = 기준일, 손익 비율 1): 발행비 중 지배 납입분 E = X x C / (K + X) 를 연결 비용, 비지배 귀속 n0 x E,
    비지배지분 = n1 x Eq_S, 이익잉여금 = 전기말 + 지배 귀속
  단계취득(FVOCI, 별도 누적원가): 연결상 장부금액 = 별도 장부금액 - 대체손익 = 공정가치 이면 재측정 0, 별도 대체손익 제거,
    OCI 이익잉여금 대체(처리 칸), 영업권 = 공정가치 + 추가 대가 + n x 순자산 - 순자산
  지배력 상실(K-IFRS, 기초일 상실, 잔여 관계기업): 처분손익 = 대가 + 잔여 공정가치 - p x 상실일 순자산 - 영업권,
    잔여지분 = 공정가치 + r x 상실 후 순이익 누계(관계기업 시트), 투자차액 상각 없음
"""
import datetime as dt

TYPE_PL = ('수익', '비용')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


class _S:
    def __init__(self, spec):
        st = spec.get('설정', {})
        if not str(st.get('잔액 기준(마감전/마감후)', '마감전')).startswith('마감전'):
            raise ValueError('마감전만')
        for sh in ('PPA', '채권채무', '수익비용', '미실현_재고', '미실현_유형자산', '소유관계', '우선주'):
            if spec.get(sh):
                raise ValueError(f'{sh} 있음(범위 밖)')
        self.re = st.get('이익잉여금 계정', '미처분이익잉여금')
        self.dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
        self.co = {r[0]: r for r in spec['회사']}
        subs = [c for c, r in self.co.items() if str(r[2]).startswith('종속')]
        if len(subs) != 1 or 'P' not in self.co:
            raise ValueError('지배 P, 종속 하나만')
        self.s = subs[0]
        r = self.co[self.s]
        if r[3] not in (None, '', 'KRW') or (r[4] or 0):
            raise ValueError('국내, 세율 0 만')
        self.p = float(r[5])
        self.acq = _d(r[7])
        self.cost = float(r[8])
        self.bal = {}
        for b in spec.get('잔액', []):
            self.bal[(b[0], b[1])] = (b[3], [float(v or 0) for v in b[4:]])
        self.eq0 = {a: float(v) for c, a, v, *_ in spec.get('취득시 자본', []) if c == self.s}
        self.spec = spec

    def v(self, c, a, k):
        t, vals = self.bal.get((c, a), (None, []))
        return vals[k] if k < len(vals) else 0.0

    def ni(self, c, k):
        out = 0.0
        for (cc, a), (t, vals) in self.bal.items():
            if cc == c and t in TYPE_PL:
                x = vals[k] if k < len(vals) else 0.0
                out += x if t == '수익' else -x
        return out

    def eq(self, c, k):
        return sum((vals[k] if k < len(vals) else 0.0) for (cc, a), (t, vals) in self.bal.items()
                   if cc == c and t.startswith('자본')) + self.ni(c, k)

    def re_close(self, c, k):
        return self.v(c, self.re, k) + self.ni(c, k)


def _put(out, keys, k, **kv):
    for name, val in kv.items():
        key = f'{name}@{k + 1}'
        if key in keys:
            out[key] = round(val)


def _basic(S, keys, out, adj_ok=True):
    """수기조정 Y·기초 차이(당기손익) 시나리오. 기준일1 = 취득일."""
    if S.dates[0] != S.acq:
        raise ValueError('기준일1 = 취득일만')
    s, p = S.s, S.p
    n = 1 - p
    re0 = S.eq0.get(S.re, 0.0)
    na0 = sum(S.eq0.values())
    gw = S.cost - p * na0
    r = S.co[s]
    pl_diff = len(r) > 21 and str(r[21] or '').startswith('당기손익')
    man = {}
    types = {a: t for (c, a), (t, _) in S.bal.items()}
    for row in S.spec.get('수기조정', []):
        k = int(row[0]) - 1
        if row[1] != s or str(row[9] if len(row) > 9 else '').upper()[:1] != 'Y':
            raise ValueError('수기조정은 종속기업 블록 Y 행만')
        if types.get(row[4]) in TYPE_PL:
            man[k] = man.get(k, 0.0) + float(row[7] or 0) - float(row[6] or 0)
    cum = 0.0
    re_cons = None
    for k in range(len(S.dates)):
        nis, nip = S.ni(s, k), S.ni('P', k)
        if k == 0:
            _put(out, keys, k, **{'BS.영업권': gw, 'BS.비지배지분': n * na0})
            continue
        adj = man.get(k, 0.0)
        if pl_diff and k >= 2:
            adj += S.v(s, S.re, k) - (S.v(s, S.re, k - 1) + S.ni(s, k - 1))
        cum += man.get(k, 0.0)
        ni = nip + nis + adj
        nci_ni = n * (nis + adj)
        re_cons = S.re_close('P', k) + p * (S.re_close(s, k) - re0 + cum)
        _put(out, keys, k, **{'PL.연결순이익': ni, 'PL.비지배귀속': nci_ni, 'PL.지배귀속': ni - nci_ni,
                              'BS.비지배지분': n * (S.eq(s, k) + cum), 'BS.이익잉여금': re_cons, 'BS.영업권': gw})
    return out


def _issue(S, keys, out, ev):
    s, p0 = S.s, S.p
    d = _d(ev[1])
    k_ev = S.dates.index(d)
    if ev[9] not in (1, 1.0):
        raise ValueError('이벤트일까지 손익 비율 1 만')
    q0, q1 = float(ev[3]), float(ev[4])
    C, K, X = float(ev[5]), float(ev[7]), float(ev[33])
    E = X * C / (K + X)
    na0 = sum(S.eq0.values())
    gw = S.cost - p0 * na0
    re0 = S.eq0.get(S.re, 0.0)
    re_c = None
    for k in range(len(S.dates)):
        nis, nip = S.ni(s, k), S.ni('P', k)
        n = 1 - q0
        if k < k_ev:
            ni, nci_ni, nci = nip + nis, n * nis, n * S.eq(s, k)
            re_c = S.re_close('P', k) + q0 * (S.re_close(s, k) - re0)
        elif k == k_ev:
            ni = nip + nis - E
            nci_ni = n * nis - n * E
            nci = (1 - q1) * S.eq(s, k)
            re_c = re_c + (ni - nci_ni)
        else:
            raise ValueError('이벤트 뒤 기준일 범위 밖')
        tot = S.eq('P', k) - S.v('P', S.co[s][6], k) + S.eq(s, k) + gw
        _put(out, keys, k, **{'PL.연결순이익': ni, 'PL.비지배귀속': nci_ni, 'PL.지배귀속': ni - nci_ni, 'BS.비지배지분': nci,
                              'BS.이익잉여금': re_c, 'BS.자본총계': tot})
    return out


def _step(S, keys, out, ev):
    s, p = S.s, S.p
    if len(S.dates) != 1 or ev[13] != 'FVOCI':
        raise ValueError('단계취득 FVOCI 1기간만')
    fv, C = float(ev[14]), float(ev[5])
    bv = float(ev[15]) if ev[15] not in (None, '') else S.cost - C
    oci0, oci1 = float(ev[20] or 0), float(ev[21] or 0)
    gs = float(ev[34] or 0)
    treat = ev[22] or '유지'
    if abs((bv - gs) - fv) > 0.5:
        raise ValueError('연결상 장부금액 = 공정가치 사례만(재측정 0)')
    na = sum(S.eq0.values())
    gw = fv + C + (1 - p) * na - na
    nis, nip = S.ni(s, 0), S.ni('P', 0)
    ni = nip - gs + nis
    nci_ni = (1 - p) * nis
    re_open = S.v('P', S.re, 0)
    oci_tot = oci0 + oci1
    tr = oci_tot if treat == '이익잉여금대체' else 0.0
    _put(out, keys, 0, **{'BS.영업권': gw, 'PL.연결순이익': ni, 'PL.비지배귀속': nci_ni, 'PL.지배귀속': ni - nci_ni,
                          'OCI.기타포괄손익': oci1, 'CE.이익잉여금_기말': re_open + ni - nci_ni + tr,
                          'BS.비지배지분': (1 - p) * S.eq(s, 0),
                          'BS.자본총계': S.eq('P', 0) - S.v('P', S.co[s][6], 0) + S.eq(s, 0) + gw})
    return out


def _loss(S, keys, out, ev):
    s, p = S.s, S.p
    n = 1 - p
    dd = _d(ev[1])
    k_d = next(k for k, d in enumerate(S.dates) if dd <= d)
    if dd != S.dates[k_d - 1] + dt.timedelta(days=1) or ev[26] != '관계기업':
        raise ValueError('기준일 다음 날 상실, 잔여 관계기업만')
    r, C, fv = float(ev[4]), float(ev[5]), float(ev[27])
    na0 = sum(S.eq0.values())
    gw = S.cost - p * na0
    re0 = S.eq0.get(S.re, 0.0)
    rows = {int(x[1]) - 1: x for x in S.spec.get('관계기업', []) if x[0] == s}
    gain_sep_acct = ev[11]
    re_c, inv = None, None
    for k in range(len(S.dates)):
        nip = S.ni('P', k)
        if k < k_d:
            nis = S.ni(s, k)
            ni, nci_ni = nip + nis, n * nis
            re_c = S.re_close('P', k) + p * (S.re_close(s, k) - re0)
            na_d = S.eq(s, k)
            _put(out, keys, k, **{'PL.연결순이익': ni, 'PL.비지배귀속': nci_ni, 'PL.지배귀속': ni - nci_ni,
                                  'BS.비지배지분': n * na_d, 'BS.이익잉여금': re_c})
            continue
        eqi = r * float(rows[k][3])
        if k == k_d:
            g_sep = S.v('P', gain_sep_acct, k)
            g_con = C + fv - p * na_d - gw
            ni = nip - g_sep + g_con + eqi
            inv = fv + eqi
        else:
            ni = nip + eqi
            inv += eqi
        re_c = re_c + ni
        _put(out, keys, k, **{'PL.연결순이익': ni, 'PL.지배귀속': ni, 'BS.비지배지분': 0, 'BS.이익잉여금': re_c,
                              'BS.관계기업투자': inv})
    return out


def expect(spec, keys):
    S = _S(spec)
    out = {}
    evs = spec.get('지분변동', [])
    if not evs:
        return _basic(S, keys, out)
    if len(evs) != 1:
        raise ValueError('이벤트 하나만')
    ev = list(evs[0]) + [None] * (36 - len(evs[0]))
    if ev[2] == '유상증자' and ev[33] not in (None, ''):
        return _issue(S, keys, out, ev)
    if ev[2] == '단계취득':
        return _step(S, keys, out, ev)
    if ev[2] == '지배력상실':
        return _loss(S, keys, out, ev)
    raise ValueError('범위 밖 이벤트')
