# -*- coding: utf-8 -*-
"""해외종속기업 환산 (K-IFRS 제1021호 문단 39, 41).

  - 자산·부채: 기말(마감)환율
  - 수익·비용: 기간 평균환율 (취득연도는 취득일 이후 평균, 회사별 환율 행으로 지정)
  - 자본: 역사적환율. 기초(또는 취득일) 역사적 원화 + 당기 변동 x 평균환율, 배당은 배당 시트의 표시통화 금액
  - 차이는 해외사업환산손익(기타포괄손익누계액) 계정으로 보낸다
국내 회사는 같은 틀에서 환율 1 로 처리한다 (환산차이 0).

처분 종속기업(처분일이 그 기준일의 회계연도 안): 입력 잔액의 재무상태표 계정은 0 이므로
기초 자본 + 처분일까지 손익 - 배당으로 처분일 순자산을 재구성해 한 줄(TECH_DISPOSAL)로 둔다.
"""
import consol_structure
from consol_common import EQUITY, PL, r0, TECH_DISPOSAL


def translate(m, code, k, open_eq, disposed=False):
    """회사 하나의 기준일 k 시산표를 표시통화로 환산한다.

    open_eq: dict(fc={계정: 부호금액}, hist={계정: 부호 원화}, cta=부호 원화, rate=개시환율)  기초(마감후) 또는 취득일 자본
    반환: dict(fc, krw, rows, ni_fc, ni, cta, eq_fc, eq_hist, rc, ra, ro, div_fc, div_krw)
    """
    c = m.co[code]
    fc = dict(m.bal[code][k])
    rc = m.rate(code, k, 'close')
    ra = m.rate(code, k, 'avg')
    ro = open_eq['rate'] if open_eq else rc
    if disposed:
        rc = c['disp_rate'] if c['foreign'] else 1.0
    div_krw = consol_structure.div_total(m, k, code)
    div_fc = div_krw / ra if c['foreign'] and ra else div_krw
    if disposed:
        # 처분일 순자산 재구성: 재무상태표 계정 입력은 무시
        fc = {a: v for a, v in fc.items() if m.acc[a]['type'] in PL}
        w = (c.get('loss') or {}).get('w')
        if w is not None:
            # 지배력상실 행 상실일 순자산 근거 일할·입력비율: 잔액 손익은 기간 전체, 상실일까지 몫 w 만 연결에 넣는다
            fc = {a: v * w for a, v in fc.items()}
        eq_pre = dict(open_eq['fc'])
        re = m.A['RE']
        eq_pre[re] = eq_pre.get(re, 0) + div_fc
        fc.update(eq_pre)
        tech = -sum(fc.values())
        fc[TECH_DISPOSAL] = tech
    rows_of = getattr(m, 'bal_rows', {}).get(code, set())
    if open_eq and not disposed:
        # 잔액 행이 있고 기준일 값이 0(공란)인 자본 계정은 0 잔액으로 환산 대상에 넣는다(비지배 몫 변동 배분에 필요)
        for a, o_fc in open_eq['fc'].items():
            if a not in fc and o_fc and a in rows_of and m.acc[a]['type'] in EQUITY:
                fc[a] = 0
    ni_fc = -sum(v for a, v in fc.items() if a in m.acc and m.acc[a]['type'] in PL)
    krw, rows = {}, []
    eq_fc, eq_hist = {}, {}
    for a, v in fc.items():
        t = m.acc[a]['type'] if a in m.acc else '자산'
        if t in ('자산', '부채'):
            r, kind = rc, '기말'
            x = r0(v * r)
        elif t in PL:
            r, kind = ra, '평균'
            x = r0(v * r)
        else:
            eq_fc[a] = v
            if not c['foreign']:
                x, r, kind = r0(v), 1.0, '역사적'
            else:
                o_fc = open_eq['fc'].get(a, 0)
                o_h = open_eq['hist'].get(a, 0)
                d = v - o_fc
                if not v:
                    x = 0           # 잔액 0: 역사적 원화 잔여분은 환산차이로 흡수
                elif a == m.A['RE'] and div_krw:
                    # 이익잉여금 변동 중 배당은 배당 시트 원화(배당일 환율), 나머지는 평균환율
                    rest = d - div_fc
                    x = o_h + div_krw + r0(rest * ra)
                else:
                    x = o_h + r0(d * ra)
                r = x / v if v else 0
                kind = '역사적'
            eq_hist[a] = x
        krw[a] = krw.get(a, 0) + x
        rows.append((a, t, v, kind, r, x))
    # 기초에는 있었으나 기준일에 잔액이 없는 자본 계정. 잔액 행이 있고 그 기준일 값이 0(공란)이면 정상 입력(예: 금융자산 처분으로
    # 기타포괄손익누계 0). 국내는 0, 해외는 표시통화 0 이 되고 역사적 원화 잔여분은 환산차이로 흡수된다. 잔액 행 자체가 없으면 입력 결함
    for a, o_fc in (open_eq['fc'].items() if open_eq else []):
        if a not in fc and o_fc and m.acc[a]['type'] in EQUITY and a not in rows_of:
            m.errors.append(f'환산: {code} 자본 계정 {a} 가 기초에는 있으나 기준일{k + 1} 잔액 행이 없음')
    cta = 0
    if c['foreign']:
        cta = -sum(krw.values())
        if cta:
            krw[m.A['CTA']] = krw.get(m.A['CTA'], 0) + cta
            rows.append((m.A['CTA'], '자본-OCI누계', 0, '환산차이', 0, cta))
    ni = -sum(v for a, v in krw.items() if a in m.acc and m.acc[a]['type'] in PL)
    return dict(fc=fc, krw=krw, rows=rows, ni_fc=ni_fc, ni=ni, cta=cta, cta_open=(open_eq['cta'] if open_eq else 0),
                eq_fc=eq_fc, eq_hist=eq_hist, rc=rc, ra=ra, ro=ro, div_fc=div_fc, div_krw=div_krw)


# ------------------------------------------------------------------ 해외 종속기업 자본 환율 이력(05_환율 자본환율 시트, 선택)
# 이월 자료 없이 개시를 재구성할 때 자본을 역사적 원화로 맞추는 데 쓴다(K-IFRS 제1021호 문단 39, 41. 자본 항목 환율은 명문 없음, 실무).
#   취득일 환율 행: 회사 시트 취득일 환율 칸이 공란일 때 이 값을 쓴다
#   전기말 환율 행: 첫 기간 기초 순자산 환산 환율(없으면 첫 기간 평균환율로 근사, 가정 표시)
#   자본 증감 행: 취득일부터 첫 기간 기초까지 자본 계정 증감(기능통화, 증가 +)과 그때 환율. 이익잉여금은 연도별 순이익 증가분과 그 연도 평균환율,
#                 증자는 납입일 환율. 이력 합계가 기초 잔액 변동과 다르면 남는 금액은 기초환율로 환산하고 가정으로 표시한다
HSHEET = '자본환율'
HHEAD = ['회사코드', '구분(취득일 환율/전기말 환율/자본 증감)', '계정과목(자본 증감 행)', '연도 또는 일자(참고)', '증감액(기능통화, 증가 +)', '환율', '비고']


def hist_of(m, code):
    """회사 하나의 자본 환율 이력. dict(acq=환율|None, open=환율|None, rows={계정: [(부호 금액, 환율, 연도)]}, bad=[결함])."""
    cache = getattr(m, '_fx_hist', None)
    if cache is None:
        cache = m._fx_hist = {}
        from consol_common import SIGN, s_, n_
        for i, r in enumerate((getattr(m, 'raw', None) or {}).get(HSHEET, []) or [], 2):
            r = list(r) + [None] * (len(HHEAD) - len(r))
            c = s_(r[0])
            if not c:
                continue
            h = cache.setdefault(c, dict(acq=None, open=None, rows={}, bad=[]))
            kind = s_(r[1]).replace(' ', '')
            rate = n_(r[5]) if r[5] not in (None, '') else None
            if c not in m.co or not m.co[c].get('foreign'):
                h['bad'].append(f'{i}행 해외 종속기업이 아닌 회사')
                continue
            if rate is None or rate <= 0:
                h['bad'].append(f'{i}행 환율 공란')
                continue
            if kind.startswith('취득'):
                h['acq'] = rate
            elif kind.startswith(('전기말', '기초')):
                h['open'] = rate
            elif kind.startswith(('자본', '증감')):
                a = s_(r[2])
                if a not in m.acc or m.acc[a]['type'] not in EQUITY:
                    h['bad'].append(f'{i}행 자본 계정이 아닌 계정 {a}')
                    continue
                h['rows'].setdefault(a, []).append((SIGN[m.acc[a]['type']] * n_(r[4]), rate, s_(r[3])))
            else:
                h['bad'].append(f'{i}행 구분 "{s_(r[1])}" 은 취득일 환율, 전기말 환율, 자본 증감 중 하나')
    return cache.get(code) or dict(acq=None, open=None, rows={}, bad=[])


def apply_acq_rate(m):
    """회사 시트 취득일 환율이 공란이라 가정값(첫 기준일 기말환율)을 쓴 회사에 이력의 취득일 환율을 넣는다. 한 번만."""
    if getattr(m, '_fx_hist_applied', False):
        return
    m._fx_hist_applied = True
    for code in m.subs:
        c = m.co[code]
        h = hist_of(m, code)
        for msg in h['bad']:
            m.errors.append(f'자본환율: {code} {msg}')
        if not c.get('foreign') or h['acq'] is None:
            continue
        tag = ('환율', code, '취득일 환율 미입력, 첫 기준일 기말환율 가정')
        if any(tuple(a[:3]) == tag for a in m.assumptions):
            c['acq_rate'] = h['acq']
            m.assumptions[:] = [a for a in m.assumptions if tuple(a[:3]) != tag]
            m.requests[:] = [q for q in m.requests if q[0] != f'{code} 취득일 환율']
            c['acq_rate_src'] = '이력'
        elif abs(n_rate(c['acq_rate']) - h['acq']) > 1e-9:
            m.errors.append(f'자본환율: {code} 취득일 환율 {h["acq"]} 이 회사 시트 취득일 환율 {c["acq_rate"]} 과 다름')


def n_rate(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0
