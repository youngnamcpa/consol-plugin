# -*- coding: utf-8 -*-
"""독립 손계산(사례 V3 모수 변주 기대값용): 지배기업 직접 보유 단층 종속기업과 종속기업 보유 지배기업 주식(자기주식법). 엔진 모듈을 import 하지 않는다.

입력은 사례 input JSON 을 합친 spec(시트명 -> 행), 출력은 {기대값 키: 값}. 국내(표시통화) 종속기업, 마감후 잔액, 배당·내부거래·지분변동 없음.
  종속기업 s: 지분율 a(회사 시트 또는 소유관계 지배기업 행. 0 허용 = 계약·의결권 위임 지배), 비지배율 n = 1 - a, 취득원가 C
  취득일 식별가능 순자산 NA0 = 취득시 자본 합 + Σ 비상각 PPA 차액 x (1 - 세율). 영업권 = C - a x NA0 (비지배 비례 몫 측정, 음수면 범위 밖)
  종속기업 누적 순이익 NI_s(취득 후, 마감후 잔액의 수익 - 비용. 당기 취득 연도는 그 해 손익 전부를 취득 후로 본다)
  자기주식(종속기업 s 가 보유한 지배기업 주식, 소유관계 피보유회사 = 지배기업, FVOCI, 전부 처분만):
    연결 원가 K = 연결 기준 원가 칸(공란 = 취득원가). 처분 차액 G = 처분대가 - K (처분일 <= 기준일이면). 자본으로 지배 a, 비지배 n
  비지배지분 = n x (NA0 + NI_s + G)
  연결순이익 = Σ 회사 순이익(자기주식 FVOCI 는 손익 없음)
  자산총계·자본총계 = Σ 회사 순자산 - 지배기업 장부 종속기업 투자 - 종속기업 장부 지배기업 주식 + 영업권 + PPA 차액 세후(부채 없음 가정이면 이연법인세 0)
  이익잉여금 = 지배기업 이익잉여금(장부) + Σ a x NI_s
범위 밖(예외): 다단계(종속기업이 종속기업 보유), 해외, 처분·지분변동, 상각 PPA, 배당, 내부거래, FVPL·원가 자기주식, 일부 처분, 마감전 잔액
"""
import datetime as dt

SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
OUT = ('지분변동', '배당', '미실현_재고', '미실현_유형자산', '채권채무', '수익비용', '수기조정', '관계기업', '우선주', 'PPA실현')


def _d(v):
    return dt.date.fromisoformat(str(v)[:10]) if v else None


def _f(x):
    return float(x or 0)


def expect(spec, keys):
    for sh in OUT:
        if spec.get(sh):
            raise ValueError(f'{sh} 있음(범위 밖)')
    st = spec.get('설정', {})
    if not str(st.get('잔액 기준(마감전/마감후)', '')).startswith('마감후'):
        raise ValueError('마감전 잔액(범위 밖)')
    parent = st.get('지배기업 회사코드', 'P')
    pres = st.get('표시통화', 'KRW')
    dates = [_d(st[f'기준일{i}']) for i in range(1, 7) if st.get(f'기준일{i}')]
    cos = {r[0]: r for r in spec.get('회사', [])}
    subs = [c for c in cos if c != parent]
    for c, r in cos.items():
        if (r[3] or pres) != pres:
            raise ValueError('해외(범위 밖)')
        if c != parent and r[10]:
            raise ValueError('처분(범위 밖)')
    share = {s: _f(cos[s][5]) for s in subs}
    tre = []
    for r in spec.get('소유관계', []):
        h, j = r[0], r[1]
        if j == parent:
            r = list(r) + [None] * 16
            if str(r[5]).upper() != 'FVOCI' or (r[11] not in (None, '') and _f(r[11]) != 1):
                raise ValueError('FVOCI 전부 처분 외 자기주식(범위 밖)')
            tre.append(dict(h=h, acct=r[6], K=_f(r[8]) if r[8] not in (None, '') else _f(r[7]), disp=_d(r[10]), X=_f(r[12])))
        elif h == parent:
            share[j] = _f(r[2])
        else:
            raise ValueError('다단계(범위 밖)')
    bal = spec.get('잔액', [])

    def val(r, k):
        return _f(r[4 + k]) if len(r) > 4 + k else 0.0

    def ni_co(c, k):
        return sum(-SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and r[3] in ('수익', '비용'))

    def na_co(c, k):
        return sum(SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and r[3] in ('자산', '부채'))

    def bal_of(c, acct, k):
        return sum(SIGN[r[3]] * val(r, k) for r in bal if r[0] == c and r[1] == acct)

    def fy_ni_cum(s, k):
        """취득 후 누적 순이익(기준일별 회계연도 손익 합, 취득 연도 손익 전부 포함)."""
        acq = _d(cos[s][7])
        tot = 0.0
        for i in range(k + 1):
            if dates[i] >= acq and (i == k or dates[i].year != dates[k].year):
                tot += ni_co(s, i)
        return tot

    ppa = {}
    for r in spec.get('PPA', []):
        if str(r[4]).startswith('상각') and not str(r[4]).startswith('상각 안'):
            raise ValueError('상각 PPA(범위 밖)')
        tx = _f(r[8]) if len(r) > 8 and r[8] not in (None, '') else _f(cos[r[0]][4])
        ppa[r[0]] = ppa.get(r[0], 0.0) + _f(r[3]) * (1 - tx)
    if any(_f(r[3]) and _f(cos[r[0]][4]) for r in spec.get('PPA', [])):
        raise ValueError('PPA 세효과(이연법인세 부채, 범위 밖)')
    na0 = {s: sum(_f(r[2]) for r in spec.get('취득시 자본', []) if r[0] == s) + ppa.get(s, 0.0) for s in subs}
    gw = {s: _f(cos[s][8]) - share[s] * na0[s] for s in subs}
    if any(v < 0 for v in gw.values()):
        raise ValueError('염가매수(범위 밖)')

    def G(s, k):
        return sum(t['X'] - t['K'] for t in tre if t['h'] == s and t['disp'] and t['disp'] <= dates[k])

    out = {}
    for key in keys:
        name, _, n = key.rpartition('@')
        k = int(n) - 1
        live = [s for s in subs if _d(cos[s][7]) <= dates[k]]
        if name == 'BS.비지배지분':
            v = sum((1 - share[s]) * (na0[s] + fy_ni_cum(s, k) + G(s, k)) for s in live)
        elif name == 'BS.영업권':
            v = sum(gw[s] for s in live)
        elif name == 'PL.연결순이익':
            v = ni_co(parent, k) + sum(ni_co(s, k) for s in live)
        elif name == 'PL.비지배귀속':
            v = sum((1 - share[s]) * ni_co(s, k) for s in live)
        elif name in ('BS.자본총계', 'BS.자산총계'):
            v = na_co(parent, k) + sum(na_co(s, k) for s in live)
            v -= sum(bal_of(parent, cos[s][6], k) for s in live)
            v -= sum(bal_of(t['h'], t['acct'], k) for t in tre)
            v += sum(gw[s] + ppa.get(s, 0.0) for s in live)
        elif name == 'BS.이익잉여금':
            re_p = -sum(SIGN[r[3]] * val(r, k) for r in bal if r[0] == parent and r[3] == '자본-이익잉여금')
            v = re_p + sum(share[s] * fy_ni_cum(s, k) for s in live)
        else:
            raise ValueError(f'키 {name} 범위 밖')
        out[key] = round(v)
    return out
