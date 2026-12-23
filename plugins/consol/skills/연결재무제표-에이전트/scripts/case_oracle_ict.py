# -*- coding: utf-8 -*-
"""독립 손계산(사례 V3 모수 변주 기대값용): 내부거래 기본형. 엔진 모듈을 import 하지 않는다.

취득·영업권·비지배·배당·PPA 는 case_oracle_acq.py 로 계산하고(내부거래 시트를 뺀 입력), 그 위에 내부거래 효과를 더한다.
  채권채무    채권 계정·채무 계정 공시금액에서 같은 금액 제거(양쪽 금액이 다르면 범위 밖)
  수익비용    수익·비용 공시금액에서 같은 금액 제거(순이익 불변)
  미실현_재고 기말 U = 내부매입 재고 x 이익률, 기초 U0 = 직전 회계연도말 기준일의 U(없으면 '기초 미실현이익' 칸, 없으면 0)
              재고 -U, 매출원가 +(U - U0), 이연법인세자산 +U x t, 법인세비용 -(U - U0) x t (t = 매입·보유회사 세율)
  미실현_유형자산 처분이익 G = 매각대금 - 장부금액, 기준일 미실현 U = G x 잔여월 / 내용연수(월), 월할(거래일 월초, 기준일 월말)
              거래 회계연도: 처분이익 -G, 감가상각비 -(G - U). 이후: 감가상각비 -(U0 - U). 자산 -G, 상각누계 +(G - U)
  순이익 조정 = -(U - U0) x (1 - t). 판매회사가 종속이면(상향) 비지배 몫 (1 - 지분율), 하향은 전액 지배.
  조정분개 키 ENTRY.<내부거래|미실현재고|미실현유형자산>[:<당기|개시>].<계정>: 차변 +, 대변 -.
범위 밖(예외): 해외 종속, 외부차이 이연법인세, 처분, 수기조정, 이월 JSON, 채권·채무 금액 불일치, 월할 규칙 밖 날짜
"""
import copy
import datetime as dt

import case_oracle_acq

IC = ('채권채무', '수익비용', '미실현_재고', '미실현_유형자산')
OUT = ('수기조정', '연결이월', 'CF내부거래')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _months(a, d):
    if d < a:
        return 0
    if a.day != 1:
        raise ValueError('거래일이 월초가 아님')
    m = (d.year - a.year) * 12 + d.month - a.month
    return m + 1 if (d + dt.timedelta(days=1)).day == 1 else m


def _f(x):
    return float(x or 0)


def expect(spec, keys):
    for sh in OUT:
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    st = spec.get('설정', {})
    parent = st.get('지배기업 회사코드', 'P')
    pres = st.get('표시통화', 'KRW')
    sm = int(st.get('회계연도 시작월', 1) or 1)
    cos = {r[0]: r for r in spec.get('회사', [])}
    for c, r in cos.items():
        if (r[3] or pres) != pres:
            raise ValueError('해외 종속(범위 밖)')
        if c != parent and (r[10] or (len(r) > 18 and r[18])):
            raise ValueError('처분(범위 밖)')
        if c != parent and str(r[14] or 'N').upper().startswith('Y'):
            raise ValueError('외부차이(범위 밖)')
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    re_acct = st.get('이익잉여금 계정', '미처분이익잉여금')
    dta_disc = '이연법인세자산'
    disc_of = {}
    for r in spec.get('잔액', []):
        disc_of.setdefault(r[1], r[2])

    def dsc(acct):
        return disc_of.get(acct, acct)

    def tax(c):
        return _f(cos[c][4]) if c in cos else 0.0

    def share(c):
        return 1.0 if c == parent or c not in cos else _f(cos[c][5])

    def fy_start(d):
        return dt.date(d.year if d.month >= sm else d.year - 1, sm, 1)

    ICK = ('ENTRY.내부거래', 'ENTRY.미실현재고', 'ENTRY.미실현유형자산')
    base_keys = [k for k in keys if not k.startswith(ICK)]
    base = {}
    if base_keys:
        bs = copy.deepcopy(spec)
        for sh in IC:
            bs.pop(sh, None)
        base = case_oracle_acq.expect(bs, base_keys)

    inv_rows = spec.get('미실현_재고', []) or []
    ppe_rows = spec.get('미실현_유형자산', []) or []

    def inv_u(k):
        """기준일 k(0부터) 의 재고 미실현 목록 [(판매, 매입, 재고계정, 원가계정, U)]"""
        out = []
        for r in inv_rows:
            if int(r[0]) == k + 1:
                out.append((r[1], r[2], r[5], r[6], _f(r[3]) * _f(r[4])))
        return out

    out = {}
    for key in keys:
        name, _, n = key.rpartition('@')
        k = int(n) - 1
        if k >= len(dates):
            out[key] = None
            continue
        d = dates[k]
        F = fy_start(d)
        prev_end = F - dt.timedelta(days=1)
        kp = dates.index(prev_end) if prev_end in dates else None
        ent = []      # (kind, sec, acct, amt)
        adj_bs = {}   # 공시계정 -> 자산 + / 부채 + (정상잔액 증감)
        adj_pl = {}
        sec_of = {}
        ni_adj = nci_adj = nci_ni_adj = re_adj = dta = 0.0
        # 채권채무, 수익비용
        for r in spec.get('채권채무', []) or []:
            if int(r[0]) != k + 1:
                continue
            if abs(_f(r[3]) - _f(r[6])) > 0.5:
                raise ValueError('채권채무 불일치(범위 밖)')
            a = _f(r[3])
            ent += [('내부거래', '당기', r[5], a), ('내부거래', '당기', r[2], -a)]
            adj_bs[('자산', dsc(r[2]))] = adj_bs.get(('자산', dsc(r[2])), 0) - a
            adj_bs[('부채', dsc(r[5]))] = adj_bs.get(('부채', dsc(r[5])), 0) - a
        for r in spec.get('수익비용', []) or []:
            if int(r[0]) != k + 1:
                continue
            if abs(_f(r[3]) - _f(r[6])) > 0.5:
                raise ValueError('수익비용 불일치(범위 밖)')
            a = _f(r[3])
            ent += [('내부거래', '당기', r[2], a), ('내부거래', '당기', r[5], -a)]
            adj_pl[dsc(r[2])] = adj_pl.get(dsc(r[2]), 0) - a
            adj_pl[dsc(r[5])] = adj_pl.get(dsc(r[5]), 0) - a
        # 미실현 재고
        cur = inv_u(k)
        if kp is not None:
            opn = inv_u(kp)
        else:
            opn = [(r[1], r[2], r[5], r[6], _f(r[7])) for r in inv_rows if int(r[0]) == k + 1 and _f(r[7])]
        for (s, b, ia, ca, u), sec in [(x, '당기') for x in cur] + [(x, '기초') for x in opn]:
            t = tax(b)
            sg = 1 if sec == '당기' else -1      # 기초분은 당기 환입(반대 부호)
            ent += [('미실현재고', '당기', ca, sg * u), ('미실현재고', '당기', ia, -sg * u)]
            if t:
                ent += [('미실현재고', '당기', dta_disc, sg * u * t), ('미실현재고', '당기', st.get('법인세비용 계정', '법인세비용'), -sg * u * t)]
            adj_pl[dsc(ca)] = adj_pl.get(dsc(ca), 0) + (-sg * u if _pl_rev(spec, ca) else sg * u)
            if t:
                adj_pl['법인세비용'] = adj_pl.get('법인세비용', 0) - sg * u * t
            ni_adj -= sg * u * (1 - t)
            if s != parent:
                nci_ni_adj -= sg * (1 - share(s)) * u * (1 - t)
            if sec == '기초':
                ent += [('미실현재고', '개시', re_acct, u * (1 - t)), ('미실현재고', '개시', ia, -u)]
                if t:
                    ent.append(('미실현재고', '개시', dta_disc, u * t))
        for s, b, ia, ca, u in cur:
            t = tax(b)
            adj_bs[('자산', dsc(ia))] = adj_bs.get(('자산', dsc(ia)), 0) - u
            dta += u * t
            sh_ = share(s) if s != parent else 1.0
            re_adj -= sh_ * u * (1 - t)
            if s != parent:
                nci_adj -= (1 - share(s)) * u * (1 - t)
        # 미실현 유형자산
        for r in ppe_rows:
            T = _d(r[1])
            if T is None or T > d:
                continue
            s, b = r[2], r[3]
            G = _f(r[4]) - _f(r[5])
            L = _f(r[6])
            t = tax(b)
            u_c = G * max(L - _months(T, d), 0) / L if L else G
            in_fy = T >= F
            u_o = G if in_fy else (G * max(L - _months(T, prev_end), 0) / L if L else G)
            asset, accum, dep, gain = r[7], r[8], r[9], r[10]
            if in_fy:
                ent += [('미실현유형자산', '당기', gain, G), ('미실현유형자산', '당기', asset, -G)]
                adj_pl[dsc(gain)] = adj_pl.get(dsc(gain), 0) + (-G if _pl_rev(spec, gain) else G)
            else:
                ent += [('미실현유형자산', '개시', re_acct, u_o * (1 - t)), ('미실현유형자산', '개시', asset, -G),
                        ('미실현유형자산', '개시', accum, G - u_o)]
                if t:
                    ent.append(('미실현유형자산', '개시', dta_disc, u_o * t))
            dep_adj = u_o - u_c
            if dep_adj:
                ent += [('미실현유형자산', '당기', accum, dep_adj), ('미실현유형자산', '당기', dep, -dep_adj)]
                adj_pl[dsc(dep)] = adj_pl.get(dsc(dep), 0) + (dep_adj if _pl_rev(spec, dep) else -dep_adj)
            du = u_c - (0.0 if in_fy else u_o)
            if t:
                ent += [('미실현유형자산', '당기', dta_disc, du * t), ('미실현유형자산', '당기', st.get('법인세비용 계정', '법인세비용'), -du * t)]
                adj_pl['법인세비용'] = adj_pl.get('법인세비용', 0) - du * t
            adj_bs[('자산', dsc(asset))] = adj_bs.get(('자산', dsc(asset)), 0) - G
            adj_bs[('자산', dsc(accum))] = adj_bs.get(('자산', dsc(accum)), 0) + (G - u_c)
            d_ni = -du * (1 - t)
            ni_adj += d_ni
            dta += u_c * t
            if s != parent:
                nci_ni_adj += (1 - share(s)) * d_ni
                nci_adj -= (1 - share(s)) * u_c * (1 - t)
                re_adj -= share(s) * u_c * (1 - t)
            else:
                re_adj -= u_c * (1 - t)
        head, _, rest = name.partition('.')
        if head == 'ENTRY':
            kind, _, acct = rest.partition('.')
            kind, _, sec = kind.partition(':')
            es = [e for e in ent if e[0] == kind and (not sec or e[1] == sec)]
            if kind not in ('내부거래', '미실현재고', '미실현유형자산'):
                out[key] = base.get(key)
                continue
            if acct in ('합계', '차변합계'):
                v = _pos_sum(es)
            else:
                accts = set(acct.split('+'))
                v = sum(e[3] for e in es if e[2] in accts)
            out[key] = round(v)
            continue
        if head == 'DT' and rest in ('미실현재고.기말', '미실현유형자산.기말'):
            cat = rest.split('.')[0]
            v = 0.0
            if cat == '미실현재고':
                v = sum(u * tax(b) for s_, b, ia, ca, u in cur)
            else:
                v = dta - sum(u * tax(b) for s_, b, ia, ca, u in cur)
            out[key] = round(v)
            continue
        v = base.get(key)
        if v is None:
            out[key] = None
            continue
        if head == 'BS':
            if rest == '자산총계':
                v += sum(x for (sec, _), x in adj_bs.items() if sec == '자산') + dta
            elif rest == '부채총계':
                v += sum(x for (sec, _), x in adj_bs.items() if sec == '부채')
            elif rest == '자본총계':
                v += sum(x for (sec, _), x in adj_bs.items() if sec == '자산') + dta - sum(x for (sec, _), x in adj_bs.items() if sec == '부채')
            elif rest == '비지배지분':
                v += nci_adj
            elif rest == dsc(re_acct) or rest == '이익잉여금':
                v += re_adj
            elif rest == dta_disc:
                v += dta
            else:
                v += adj_bs.get(('자산', rest), 0) + adj_bs.get(('부채', rest), 0)
        elif name == 'NCI.기말':
            v += nci_adj
        elif name in ('PL.비지배귀속', 'NCI.순이익'):
            v += nci_ni_adj
        elif name == 'PL.연결순이익':
            v += ni_adj
        elif name == 'PL.지배귀속':
            v += ni_adj - nci_ni_adj
        elif head == 'PL':
            v += adj_pl.get(rest, 0)
        elif head == 'CE' and rest.endswith('_기말') and rest[:-3] in (dsc(re_acct), '이익잉여금'):
            v += re_adj
        out[key] = round(v)
    return out


def _pos_sum(es):
    tot = {}
    for e in es:
        tot[(e[1], e[2], id(e))] = e[3]
    return sum(x for x in tot.values() if x > 0)


def _pl_rev(spec, acct):
    for r in spec.get('잔액', []):
        if r[1] == acct:
            return r[3] == '수익'
    return False
