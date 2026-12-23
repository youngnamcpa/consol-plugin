# -*- coding: utf-8 -*-
"""독립 손계산(사례 V3 모수 변주 기대값용): 관계기업 지분법 기본형. 엔진 모듈을 import 하지 않는다.

입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값 또는 None}. 기준일마다 취득일부터 직접 계산한다.
  지분율 p, 원가 C, 취득일 순자산 N0 = 취득시 자본 합, 기준일 순자산 N_k(관계기업 시트, 순이익·기타포괄손익·배당 반영 후)
  미실현 지분 U_k = p x Σ 미실현 x a, a = 1 - 판매 관계기업 세율(상향, 관계기업 세후 순이익 기준) 또는 1(하향)
    재고: 미실현 = 내부매입 재고 x 이익률(그 기준일 행)
    유형자산: 미실현 = G - 실현, G = 매각대금 - 장부금액. 매입회사 외부 처분일 <= 기준일이면 실현 = G(상각 자산 포함),
              아니면 상각 자산 실현 = G x min(경과월, 내용연수) / 내용연수(월할, 거래일 월초), 비상각 0
  공정가치 차액(비상각만) FV_d = Σ 차액 x (1 - 세율) x (1 - 날짜 d 까지 PPA실현 시트 실현 비율 누계)
  투자주식 = C + p x (N_k - N0) - p x (FV_취득일 - FV_k) - U_k      (영업권 비상각, 염가매수 없음)
  지분법손익 = p x 당기순이익_k - p x (FV_직전 회계연도말 - FV_k) - (U_k - U_직전 회계연도말)
  비지배지분(종속기업 S 가 관계기업 보유, 소유관계 시트) = (1 - s) x (S 자본_k + S PPA 차액 x (1 - 세율)(비상각만)
              + p x (N_k - N0) - U_k)
범위 밖(예외): 관계기업 상각 PPA·투자차액 상각(일반기업회계기준)·염가매수, 해외, 처분·지분변동, 손상, 지분법 장부, 외부차이,
  관계기업 상호간 거래, 관계기업이 보유한 관계기업, 이월 JSON, 연결 범위 밖 키
"""
import datetime as dt

SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
OUT = ('지분변동', '연결이월', '수기조정', '우선주', '지분법')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _f(x):
    return float(x or 0)


def _months(a, d):
    if d < a:
        return 0
    if a.day != 1:
        raise ValueError('거래일이 월초가 아님(월할 규칙 범위 밖)')
    m = (d.year - a.year) * 12 + d.month - a.month
    return m + 1 if (d + dt.timedelta(days=1)).day == 1 else m


def expect(spec, keys):
    for sh in OUT:
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    st = spec.get('설정', {})
    if str(st.get('적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)') or 'K-IFRS').startswith('일반'):
        raise ValueError('일반기업회계기준(범위 밖)')
    post = str(st.get('잔액 기준(마감전/마감후)', '마감전')).startswith('마감후')
    parent = st.get('지배기업 회사코드', 'P')
    pres = st.get('표시통화', 'KRW')
    sm = int(st.get('회계연도 시작월', 1) or 1)
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    cos = {r[0]: r for r in spec.get('회사', [])}
    asc = {c: r for c, r in cos.items() if str(r[2]).startswith(('관계', '공동'))}
    subs = [c for c, r in cos.items() if c != parent and c not in asc]
    for c, r in cos.items():
        if (r[3] or pres) != pres:
            raise ValueError('해외(범위 밖)')
        if c != parent and (r[10] or (len(r) > 18 and r[18])):
            raise ValueError('처분(범위 밖)')
        if c in asc and (str(r[14] or 'N').upper().startswith('Y') or str(r[20] or '').startswith('지분법')):
            raise ValueError('외부차이·지분법 장부(범위 밖)')
    appa = [r for r in spec.get('PPA', []) if r[0] in asc]
    if any(str(r[4]).startswith('상각') and not str(r[4]).startswith('상각 안') for r in appa):
        raise ValueError('관계기업 상각 공정가치 차액(범위 밖)')
    areal = [r for r in spec.get('PPA실현', []) if r[0] in asc]
    holder = {a: parent for a in asc}
    hshare = {}
    for r in spec.get('소유관계', []):
        h, j = r[0], r[1]
        if j in asc:
            if h in asc:
                raise ValueError('관계기업이 보유한 관계기업(범위 밖)')
            holder[j] = h
            hshare[j] = _f(r[2])
        elif h == parent:
            hshare[j] = _f(r[2])
        else:
            raise ValueError('다단계 종속(범위 밖)')
    for e in spec.get('미실현_재고', []) + spec.get('미실현_유형자산', []):
        pair = (e[1], e[2]) if len(e) < 12 else (e[2], e[3])
        if all(c in asc for c in pair):
            raise ValueError('관계기업 상호간 거래(범위 밖)')
    bal = spec.get('잔액', [])
    rows = {(r[0], int(r[1])): r for r in spec.get('관계기업', [])}
    na0 = {a: sum(_f(r[2]) for r in spec.get('취득시 자본', []) if r[0] == a) for a in asc}

    def share(a):
        return hshare.get(a, _f(asc[a][5]))

    def val(r, k):
        return _f(r[4 + k]) if len(r) > 4 + k else 0.0

    def ni_co(c, k):
        return sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and r[3] in ('수익', '비용'))

    def eq_co(c, k):
        e = sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and str(r[3]).startswith('자본'))
        return e if post else e + ni_co(c, k)

    def at(seller):
        return 1 - _f(asc[seller][4]) if seller in asc else 1.0

    def u(a, k):
        if k < 0:
            return 0.0
        d = dates[k]
        p = share(a)
        tot = 0.0
        for e in spec.get('미실현_재고', []):
            if int(e[0]) != k + 1 or a not in (e[1], e[2]):
                continue
            tot += _f(e[3]) * _f(e[4]) * at(e[1])
        for e in spec.get('미실현_유형자산', []):
            t0 = _d(e[1])
            if a not in (e[2], e[3]) or t0 is None or t0 > d:
                continue
            G = _f(e[4]) - _f(e[5])
            life = int(_f(e[6]))
            ext = _d(e[12]) if len(e) > 12 else None
            if ext is not None and ext <= d:
                real = G
            elif life > 0:
                real = G * min(_months(t0, d), life) / life
            else:
                real = 0.0
            tot += (G - real) * at(e[2])
        return round(p * tot)

    def fy(d):
        return dt.date(d.year if d.month >= sm else d.year - 1, sm, 1)

    def prev_fy_end(k):
        F = fy(dates[k])
        j = [i for i in range(k) if dates[i] < F]
        return j[-1] if j else -1

    def fvn(a, d):
        tot = 0.0
        for r in appa:
            if r[0] != a:
                continue
            q = sum(_f(x[3]) if x[3] not in (None, '') else 1.0 for x in areal if x[0] == a and x[1] == r[1] and _d(x[2]) <= d)
            tx = _f(r[8]) if len(r) > 8 and r[8] not in (None, '') else _f(asc[a][4])
            tot += _f(r[3]) * (1 - tx) * (1 - q)
        return tot

    for a in asc:
        if _f(asc[a][8]) - share(a) * (na0[a] + fvn(a, _d(asc[a][7]))) < 0:
            raise ValueError('염가매수(범위 밖)')

    def inv(a, k):
        if _d(asc[a][7]) > dates[k]:
            return None
        fv0 = fvn(a, _d(asc[a][7]))
        return (_f(asc[a][8]) + round(share(a) * (_f(rows[(a, k + 1)][2]) - na0[a])) - round(share(a) * (fv0 - fvn(a, dates[k])))
                - u(a, k))

    def pl(a, k):
        if _d(asc[a][7]) > dates[k]:
            return 0.0
        j = prev_fy_end(k)
        uo = u(a, j) if j >= 0 and _d(asc[a][7]) <= dates[j] else 0.0
        fo = fvn(a, dates[j]) if j >= 0 and _d(asc[a][7]) <= dates[j] else fvn(a, _d(asc[a][7]))
        return round(share(a) * _f(rows[(a, k + 1)][3])) - round(share(a) * (fo - fvn(a, dates[k]))) - (u(a, k) - uo)

    out = {}
    for key in keys:
        name, _, n = key.rpartition('@')
        k = int(n) - 1
        if k >= len(dates):
            out[key] = None
        elif name == 'PL.지분법손익':
            out[key] = sum(pl(a, k) for a in asc)
        elif name == 'BS.관계기업투자':
            out[key] = sum(inv(a, k) or 0 for a in asc)
        elif name == 'BS.비지배지분':
            tot = 0.0
            for s in subs:
                cr = cos[s]
                s_sh = hshare.get(s, _f(cr[5]))
                tax = _f(cr[4])
                fv = 0.0
                for p_ in spec.get('PPA', []):
                    if p_[0] != s:
                        continue
                    if str(p_[4]).startswith('상각'):
                        raise ValueError('종속기업 상각 PPA(범위 밖)')
                    fv += _f(p_[3]) * (1 - (_f(p_[8]) if p_[8] not in (None, '') else tax))
                eqa = sum(inv(a, k) - _f(asc[a][8]) for a in asc if holder[a] == s and inv(a, k) is not None)
                tot += (1 - s_sh) * (eq_co(s, k) + fv + eqa)
            out[key] = round(tot)
        else:
            raise ValueError(f'키 {name} 범위 밖')
    return out
