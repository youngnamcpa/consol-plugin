# -*- coding: utf-8 -*-
"""독립 손계산(자본 내부 대체, 지배기업 별도 투자주식 손상 되돌림, 현금흐름표 미제출 회사, 수기조정 비지배 배분 누계가 있는 종속기업 처분).

엔진 모듈을 import 하지 않는다. 입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값}.
범위: 지배기업 P 와 종속기업 S 하나(국내, 세율 0, 잔액 마감전, 12월 결산, PPA·내부거래·배당 없음, 기준일1 = 취득일 또는 취득 연도말).
범위 밖이면 ValueError.

기호  p = 지배 지분율, n = 1 - p, NI_X(k) = 회사 X 수익 - 비용, Eq_S(k) = S 자본 계정 합 + NI_S(k), NA0 = 취득시 자본 합
  영업권 GW = 취득대가 - p x NA0
  I(k) = 지배기업 손상차손 계정 금액(회사 시트 24번째 칸, 손상 +, 환입 -), Y(k) = 수기조정 비지배 배분 Y 손익(이익 +), Ycum = Y 누계
  D(k) = 기초 이익잉여금 차이(회사 시트 22번째 칸 당기손익): S 기초 이익잉여금 - (전기말 이익잉여금 + 전기 NI_S)
  연결순이익 = NI_P + I + NI_S + Y + D, 비지배귀속 = n x (NI_S + Y + D)
  비지배지분 = n x (Eq_S + Ycum)
  연결 이익잉여금(k) = 연결 이익잉여금(k-1) + 지배귀속(k). 첫 기준일 = 지배기업 이익잉여금 + 지배기업 NI(취득일이면 0) + p x NI_S
  자본총계 = (P 자본 - P 투자주식 장부(차감 계정 포함)) + Eq_S + GW + Ycum(자산 조정 누계)
  자본금·자본잉여금(공시) = 지배기업 금액(종속기업 자본 항목은 대체 여부와 상관없이 전액 상계)
  비례 유상감자(이벤트일 = 기준일, 손익 비율 1, 지배 환급 = p x 감자액): 자본거래 차액 0, 위 식 그대로
  전부 처분(기준일 다음 날, 처분 연도 S 손익 0): 연결 처분손익 = 처분대가 - (p x (Eq_S(직전) + Ycum) + GW),
    지배기업 장부 처분손익 G_sep 는 제거. 연결순이익 = NI_P - G_sep + 연결 처분손익
  CF(S 현금흐름표 미제출, P 는 제출, 연결조정 손익 없음): 기초현금 = P·S 전기말 현금 합, 영업 = P 영업 합계 + (S 현금 기말 - 기초),
    기말현금 = 현금 합, 당기순이익 줄 = P 당기순이익 행 + NI_S, 기타(자료 미제출) = S 현금 증감 - NI_S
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
        for sh in ('PPA', '채권채무', '수익비용', '미실현_재고', '미실현_유형자산', '소유관계', '우선주', '배당', '관계기업'):
            if spec.get(sh):
                raise ValueError(f'{sh} 있음(범위 밖)')
        self.re = st.get('이익잉여금 계정', '이익잉여금')
        self.dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
        self.co = {r[0]: list(r) + [None] * (26 - len(r)) for r in spec['회사']}
        subs = [c for c, r in self.co.items() if str(r[2]).startswith('종속')]
        if len(subs) != 1 or 'P' not in self.co:
            raise ValueError('지배 P, 종속 하나만')
        self.s = subs[0]
        r = self.co[self.s]
        if r[3] not in (None, '', 'KRW') or (r[4] or 0):
            raise ValueError('국내, 세율 0 만')
        self.p = float(r[5])
        self.inv = r[6]
        self.acq = _d(r[7])
        self.cost = float(r[8])
        self.disp = _d(r[10])
        self.dpx = float(r[11] or 0)
        self.pl_diff = str(r[21] or '').startswith('당기손익')
        self.imp = r[23] or None
        self.contra = r[24] or None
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

    def cash(self, c, k):
        return self.v(c, '현금', k)


def _put(out, keys, k, **kv):
    for name, val in kv.items():
        key = f'{name}@{k + 1}'
        if key in keys:
            out[key] = round(val)


def expect(spec, keys):
    S = _S(spec)
    s, p = S.s, S.p
    n = 1 - p
    for ev in spec.get('지분변동', []):
        typ = ev[2]
        if typ in ('주식배당', '무상증자', '무상감자', '결손보전', '이익소각'):
            continue
        if typ == '유상감자' and abs(float(ev[3]) - float(ev[4])) < 1e-12 and ev[9] in (1, 1.0) \
                and abs(float(ev[5]) - p * abs(float(ev[7]))) < 0.5 and _d(ev[1]) in S.dates:
            continue
        raise ValueError(f'범위 밖 이벤트 {typ}')
    types = {a: t for (c, a), (t, _) in S.bal.items()}
    man = {}
    for row in spec.get('수기조정', []):
        k = int(row[0]) - 1
        if row[1] != s or str(row[9] if len(row) > 9 else '').upper()[:1] != 'Y':
            raise ValueError('수기조정은 종속기업 블록 Y 행만')
        if types.get(row[4]) in TYPE_PL:
            man[k] = man.get(k, 0.0) + float(row[7] or 0) - float(row[6] or 0)
    na0 = sum(S.eq0.values())
    gw = S.cost - p * na0
    ycum = 0.0
    out = {}
    re_c = None
    k_d = None
    if S.disp:
        k_d = next(k for k, d in enumerate(S.dates) if S.disp <= d)
        if S.disp != S.dates[k_d - 1] + dt.timedelta(days=1):
            raise ValueError('처분일 = 직전 기준일 다음 날만')
    for k in range(len(S.dates)):
        nip, nis = S.ni('P', k), S.ni(s, k)
        imp = S.v('P', S.imp, k) if S.imp else 0.0
        if k_d is not None and k == k_d:
            # 지배기업 장부 처분손익 = 처분대가 - 처분 직전 장부(투자주식 + 차감 계정)
            book = S.v('P', S.inv, k - 1) + (S.v('P', S.contra, k - 1) if S.contra else 0.0)
            g_sep = S.dpx - book
            g_con = S.dpx - (p * (S.eq(s, k - 1) + ycum) + gw)
            ni = nip + imp - g_sep + g_con
            re_c = re_c + ni
            _put(out, keys, k, **{'PL.연결순이익': ni, 'PL.지배귀속': ni, 'PL.비지배귀속': 0, 'BS.비지배지분': 0,
                                  'BS.이익잉여금': re_c, 'CE.이익잉여금_기말': re_c,
                                  'BS.자본총계': S.eq('P', k) - S.v('P', S.inv, k) - (S.v('P', S.contra, k) if S.contra else 0.0)})
            continue
        if k_d is not None and k > k_d:
            raise ValueError('처분 뒤 기준일 범위 밖')
        y = man.get(k, 0.0)
        d = 0.0
        if S.pl_diff and k >= 1 and S.acq < dt.date(S.dates[k].year, 1, 1):
            # 이월 기간(취득 연도 다음 회계연도부터): 기초 이익잉여금 - 전기말 이익잉여금(마감 후)
            d = S.v(s, S.re, k) - (S.v(s, S.re, k - 1) + S.ni(s, k - 1))
        ycum += y
        ni = nip + imp + nis + y + d
        nci_ni = n * (nis + y + d)
        own = ni - nci_ni
        if re_c is None:
            re_c = S.v('P', S.re, k) + nip + imp + p * (nis + y + d)
        else:
            re_c = re_c + own
        inv_book = S.v('P', S.inv, k) + (S.v('P', S.contra, k) if S.contra else 0.0)
        tot = S.eq('P', k) - inv_book + S.eq(s, k) + gw + ycum
        out_k = {'PL.연결순이익': ni, 'PL.비지배귀속': nci_ni, 'PL.지배귀속': own, 'BS.비지배지분': n * (S.eq(s, k) + ycum),
                 'BS.이익잉여금': re_c, 'CE.이익잉여금_기말': re_c, 'BS.자본총계': tot, 'BS.영업권': gw,
                 'BS.자본금': S.v('P', '자본금', k), 'BS.자본잉여금': S.v('P', '자본잉여금', k)}
        _put(out, keys, k, **out_k)
        if spec.get('CF') and k >= 1:
            cos_cf = {r[0] for r in spec['CF'] if int(r[1]) == k + 1}
            if s in cos_cf or 'P' not in cos_cf:
                raise ValueError('CF: P 제출, S 미제출 기준일만')
            p_op = sum(float(r[5]) for r in spec['CF'] if int(r[1]) == k + 1 and r[0] == 'P' and r[2] == '영업')
            p_ni = sum(float(r[5]) for r in spec['CF'] if int(r[1]) == k + 1 and r[0] == 'P' and r[6] == '당기순이익')
            if any(r[2] in ('투자', '재무') for r in spec['CF'] if int(r[1]) == k + 1):
                raise ValueError('CF: 영업활동만')
            _put(out, keys, k, **{'CF.기초현금': S.cash('P', k - 1) + S.cash(s, k - 1),
                                  'CF.영업': p_op + S.cash(s, k) - S.cash(s, k - 1),
                                  'CF.기말현금': S.cash('P', k) + S.cash(s, k),
                                  'CFL.영업/기타(자료 미제출)': S.cash(s, k) - S.cash(s, k - 1) - nis,
                                  'CFL.영업/당기순이익': p_ni + nis})
    return out
