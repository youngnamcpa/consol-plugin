# -*- coding: utf-8 -*-
"""독립 손계산(사례 V3 모수 변주 기대값용): 연결 현금흐름표 항목 기본형(CFL.* 키). 엔진 모듈을 import 하지 않는다.

합산법: 연결 항목 = 회사별 같은 (활동, 항목) 금액 합(원화 회사만) - 내부 현금흐름 제거.
  종속기업 배당(지배기업 수취액 R): 지배 '배당금의 수취' -R, 종속 '배당금의 지급' +R, 지배 '배당금수익' 조정 줄 +R, 당기순이익 줄 -R
  CF내부거래 시트: 해당 회사 (활동, 항목) 금액에서 제거액을 뺀다
  당기순이익 줄 = 회사 당기순이익 줄 합 - R (다른 연결조정 손익이 있으면 범위 밖)
항목명은 설정 'CF항목 배당금수취', 'CF항목 배당금지급', 'CF항목 배당금수익 조정'(공란이면 기본값).
범위 밖(예외): 해외 종속, 종속 취득·처분 대가 태그, 처분, 당기순이익 줄을 묻는데 내부거래·미실현·PPA·수기조정이 있는 경우
"""
DEF = {'CF항목 배당금수취': '배당금의 수취', 'CF항목 배당금지급': '배당금의 지급', 'CF항목 배당금수익 조정': '배당금수익'}
NI_OUT = ('채권채무', '수익비용', '미실현_재고', '미실현_유형자산', 'PPA', '수기조정', '연결이월')


def expect(spec, keys):
    st = spec.get('설정', {})
    parent = st.get('지배기업 회사코드', 'P')
    pres = st.get('표시통화', 'KRW')
    nm = {k: (st.get(k) or v) for k, v in DEF.items()}
    cos = {r[0]: r for r in spec.get('회사', [])}
    for c, r in cos.items():
        if (r[3] or pres) != pres:
            raise ValueError('해외 종속(범위 밖)')
        if c != parent and (r[10] or (len(r) > 18 and r[18])):
            raise ValueError('처분(범위 밖)')
    cf = spec.get('CF', []) or []
    for r in cf:
        if r[6] and r[6] != '당기순이익':
            raise ValueError(f'연결태그 {r[6]}(범위 밖)')
    out = {}
    for key in keys:
        name, _, n = key.rpartition('@')
        head, _, rest = name.partition('.')
        if head != 'CFL':
            out[key] = None
            continue
        k = int(n)
        act, _, item = rest.rpartition('/')
        lines = {}
        ni_tag = None
        for r in cf:
            if int(r[1]) != k or r[2] == '기초현금':
                continue
            lines[(r[0], r[2], r[4])] = lines.get((r[0], r[2], r[4]), 0.0) + float(r[5] or 0)
            if r[6] == '당기순이익':
                ni_tag = (r[2], r[4])

        def bump(co, it, amt, prefer=None):
            hit = [x for x in lines if x[0] == co and x[2] == it and (prefer is None or x[1] == prefer)]
            if not hit:
                hit = [x for x in lines if x[0] == co and x[2] == it]
            if hit:
                lines[hit[0]] += amt
                return True
            return False
        ni_adj = 0.0
        for r in spec.get('배당', []) or []:
            if int(r[0]) != k or r[2] != parent or r[1] not in cos or r[1] == parent:
                continue
            R = float(r[4] or 0)
            bump(parent, nm['CF항목 배당금수취'], -R)
            bump(r[1], nm['CF항목 배당금지급'], R)
            bump(parent, nm['CF항목 배당금수익 조정'], R)
            ni_adj -= R
        for r in spec.get('CF내부거래', []) or []:
            if int(r[0]) != k:
                continue
            if not bump(r[1], r[3], -float(r[4] or 0), prefer=r[2]):
                raise ValueError('CF내부거래 대상 항목 없음')
        is_ni = ni_tag is not None and item == ni_tag[1]
        if is_ni:
            if any(spec.get(sh) for sh in NI_OUT):
                raise ValueError('당기순이익 줄 연결조정(범위 밖)')
            lines_ni = sum(v for (co, a, it), v in lines.items() if it == item and (not act or a == act))
            out[key] = round(lines_ni + ni_adj)
            continue
        hit = [v for (co, a, it), v in lines.items() if it == item and (not act or a == act)]
        out[key] = round(sum(hit)) if hit else None
    return out
