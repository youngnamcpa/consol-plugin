# -*- coding: utf-8 -*-
"""입력 폴더 대사(verify_consol 의 V32~V35). 결과 JSON 에 원천이 없는 오류를 입력 시트를 직접 읽어 다시 계산해 잡는다(G8 공백).

엔진 계산 모듈은 쓰지 않는다. 입력은 consol_io.read_folder 로 읽은 원시 행(시트명별 행 목록, 금액은 정상잔액 부호)만 쓴다.

  V32 환율: 해외 회사(기능통화 != 표시통화)의 엔진 마감·평균환율 = 05_환율 입력값(회사 행 우선, 처분 기간 마감환율 제외).
      입력 자체 점검: 기간 평균환율이 기초(전 회계연도말)·기말 환율 범위 밖이면 REVIEW(기말·평균 칸이 바뀌었을 가능성.
      환율이 기간 중 크게 오르내리면 정상 입력도 범위 밖일 수 있어 FAIL 로 보지 않는다)
  V33 취득시 자본 이익잉여금: 취득 기준일(취득일이 그 회계기간 안)의 종속기업 이익잉여금(마감전, 입력 잔액) + 당기 배당(기능통화)
      = 00 취득시 자본 이익잉여금. 입력 규약(취득연도 종속기업은 취득일 이후 손익만, 이익잉여금은 취득일 금액)상 차이는
      취득시 자본 입력 오류. 그 종속기업에 기타포괄손익누계 계정이 있으면 OCI 의 이익잉여금 대체일 수 있어 REVIEW,
      차이가 당기 배당과 같으면(잔액이 배당 차감 전) 취득시 자본은 맞고 잔액 기준 문제라 REVIEW.
      차이가 자본 내부 대체(자본-기타 잔액 변동 - 지분변동 시트 유상 자본 변동 = 결손보전·주식배당 등)와 같으면 INFO
  V34 내부거래 상계: 02 채권채무·수익비용 시트 행에서 계정별 상계액(채무·수익 차변, 채권·비용 대변, 원 단위 반올림)을 다시 더해
      엔진 내부거래 분개(차이 줄 제외)의 계정별 순액과 대사
  V44 연결 현금흐름표 줄별 연결범위 재분류: 01 CF 연결태그(종속취득대가·종속처분대가) 행을 대상회사별로 나눠 원래 줄 되돌림과 순현금 줄을
      독립 재계산(줄 합계만 맞고 줄 배치가 틀린 경우, 예 같은 항목명 줄에 여러 종속기업 대가가 있을 때 중복 되돌림)
  V35 미실현 재고 제거: 02 미실현_재고 시트 행(판매·매입회사가 연결 범위 안)의 기말 미실현이익 = 기말 내부매입 재고 x 매출총이익률
      (원 단위 반올림) - 중복 평가충당금(10번째 칸)을 재고 계정별로 더해, 엔진 미실현재고 분개의 재고 계정 누계(개시 포함) = - 기말 미실현이익과 대사
  V19 입력(지분변동 시트 행 직접 읽기): 단계취득 지배기업 장부 대체손익 = 지배기업 잔액 그 계정의 취득 기준일 손익(이익 +, 다르면 REVIEW:
      계정을 다른 거래와 함께 쓰거나 금액 입력 오류), 엔진 단계취득 분개의 대체손익 제거 줄 = - 입력값.
      지분율 변동 유상증자 신주발행비 총액: 지배기업 대가 <= 순자산 변동액 + 발행비(발행 총액), 넘으면 REVIEW
  V05 입력(회사 시트 24번째 칸 지배기업 장부 종속기업투자 손상차손 계정): 엔진 별도손상환원 당기 분개의 그 계정 순액 = - 지배기업 잔액
      그 계정 기준일 금액(입력 직접 읽기). 계정 행이 없으면 FAIL
"""
import datetime as dt
from decimal import Decimal, ROUND_HALF_UP

EPS = 1e-9


def _s(v):
    return '' if v is None else str(v).strip()


def _n(v):
    if v is None or v == '':
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        try:
            return float(str(v).replace(',', ''))
        except ValueError:
            return 0.0


def _r0(x):
    return int(Decimal(repr(float(x))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def _k(v):
    try:
        return int(_n(v)) - 1
    except (TypeError, ValueError):
        return None


def _d(v):
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v)[:10])
    except ValueError:
        return None


def load(inp):
    """inp: 입력 폴더 경로 또는 이미 읽은 원시 dict. 반환 원시 dict 또는 None."""
    if inp is None:
        return None
    if isinstance(inp, dict):
        return inp
    import consol_io
    return consol_io.read_folder(inp)


def _rates(raw):
    out = {}
    for r in raw.get('환율') or []:
        ccy, k = _s(r[0]), _k(r[1])
        if not ccy or k is None or k < 0:
            continue
        code = _s(r[4]) if len(r) > 4 else ''
        out[(ccy, k, code or None)] = dict(close=_n(r[2]) or None, avg=_n(r[3]) or None)
    return out


def _rate(R, ccy, k, kind, code):
    x = R.get((ccy, k, code))
    if x and x.get(kind):
        return x[kind]
    return (R.get((ccy, k, None)) or {}).get(kind)


def v32(R, raw, add):
    meta = R['meta']
    rates = _rates(raw)
    for P in R['periods']:
        k, lab = P['k'], P['label']
        for c in P['scope']:
            co = meta['co'][c]
            if not co.get('foreign'):
                continue
            ccy = co['ccy']
            t = P['tr'][c]
            ec, ea = _rate(rates, ccy, k, 'close', c), _rate(rates, ccy, k, 'avg', c)
            if 'disp' not in (P['info'].get(c) or {}):
                ok = ec is not None and abs(t['rc'] - ec) < EPS
                add(k, 'V32', f'{lab} {c} 마감환율 = 05_환율 입력({ccy})', (t['rc'] - ec) if ec is not None else '입력 없음', ok)
            ok = ea is not None and abs(t['ra'] - ea) < EPS
            add(k, 'V32', f'{lab} {c} 평균환율 = 05_환율 입력({ccy})', (t['ra'] - ea) if ea is not None else '입력 없음', ok)
    # 입력 자체 점검: 기간 평균환율이 기초·기말 환율 범위 안
    by_date = {P['date']: P['k'] for P in R['periods']}
    for P in R['periods']:
        k = P['k']
        f0 = _d(P['fy_start'])
        prev = by_date.get((f0 - dt.timedelta(days=1)).isoformat()) if f0 else None
        if prev is None:
            continue
        for (ccy, kk, code), x in rates.items():
            if kk != k or code is not None:
                continue
            c0, c1, a = _rate(rates, ccy, prev, 'close', None), x.get('close'), x.get('avg')
            if not (c0 and c1 and a):
                continue
            lo, hi = min(c0, c1), max(c0, c1)
            if a < lo - EPS or a > hi + EPS:
                add(k, 'V32', f'{P["label"]} {ccy} 기간 평균환율 {a:,.4f} 이 기초 {c0:,.4f}·기말 {c1:,.4f} 환율 범위 밖(기말·평균 칸 확인)',
                    a, False, level='REVIEW')


def _bal_rows(raw, code):
    return [r for r in raw.get('잔액') or [] if _s(r[0]) == code and _s(r[1])]


def v33(R, raw, add):
    meta = R['meta']
    tol = meta['tol']
    rates = _rates(raw)
    post = _s(raw.get('settings', {}).get('잔액 기준(마감전/마감후)')).startswith('마감후')
    multi = any(_s(r[0]) or _s(r[1]) for r in raw.get('소유관계') or [])
    for P in R['periods']:
        k, lab = P['k'], P['label']
        f0, d1 = _d(P['fy_start']), _d(P['date'])
        for s in P['scope'][1:]:
            co = meta['co'][s]
            acq = _d(co.get('acq'))
            if acq is None or not (f0 <= acq <= d1) or 'disp' in (P['info'].get(s) or {}):
                continue
            rows = _bal_rows(raw, s)
            typ = {_s(r[1]): _s(r[3]) for r in rows}
            if not rows or 4 + k >= max(len(r) for r in rows):
                continue
            re_bal = sum(_n(r[4 + k]) for r in rows if _s(r[3]) == '자본-이익잉여금')
            if post:
                re_bal -= sum(_n(r[4 + k]) for r in rows if _s(r[3]) == '수익') - sum(_n(r[4 + k]) for r in rows if _s(r[3]) == '비용')
            dv = [_n(r[3]) for r in raw.get('배당') or [] if _k(r[0]) == k and _s(r[1]) == s]
            # 소유관계 시트가 있으면 수취회사별 행에 같은 지급 총액을 반복한다(최댓값), 아니면 행 합계(배당 시트 규약)
            div = (max(dv) if multi else sum(dv)) if dv else 0
            if co.get('foreign') and div:
                a = _rate(rates, co['ccy'], k, 'avg', s)
                div = div / a if a else 0
            acq_re = sum(_n(r[2]) for r in raw.get('취득시 자본') or [] if _s(r[0]) == s and typ.get(_s(r[1])) == '자본-이익잉여금')
            d = re_bal + div - acq_re
            lim = max(tol, 0.5) + (1 if co.get('foreign') else 0)
            ok = abs(d) <= lim
            # 자본 내부 대체(결손보전·주식배당·무상증자·무상감자): 자본-기타 잔액 변동 중 유상 자본 변동 이벤트(지분변동 시트)로 설명되지 않는
            # 금액만큼 이익잉여금이 반대로 움직였으면 입력 오류가 아니다(정상잔액 부호, 증가 +)
            recl = _recl_in(raw, s, k, f0, d1, rows)
            recl_ok = (not ok) and abs(recl) >= 0.5 and abs(d + recl) <= lim
            if recl_ok:
                add(k, 'V33', f'{lab} {s} 취득 기준일 이익잉여금 + 당기 배당 + 자본 내부 대체 {recl:,.0f} = 취득시 자본 이익잉여금',
                    round(d + recl, 2), True, level='INFO')
                continue
            has_oci = any(t == '자본-OCI누계' for t in typ.values())
            no_div = bool(div) and abs(d - div) <= lim      # 이익잉여금 잔액이 당기 배당을 빼지 않은 금액(잔액 기준 문제, 취득시 자본은 맞음)
            if no_div:
                note = '이익잉여금 잔액이 당기 배당 전 금액(취득시 자본과 같음). 마감전 잔액은 배당 차감 후 금액인지 확인'
            elif has_oci:
                note = '취득시 자본 이익잉여금 입력 오류 또는 기타포괄손익누계의 이익잉여금 대체 확인'
            else:
                note = '취득시 자본 이익잉여금 입력 오류(취득연도 이익잉여금 잔액은 취득일 금액 - 당기 배당)'
            add(k, 'V33', f'{lab} {s} 취득 기준일 이익잉여금(입력 잔액) + 당기 배당 = 취득시 자본 이익잉여금(입력)', round(d, 2), ok,
                level='REVIEW' if (has_oci or no_div) else 'FAIL', note='' if ok else note)


_CAP_SIGN = {'유상증자': 1, '증자': 1, '유상감자': -1, '감자': -1, '자기주식취득': -1, '자기주식처분': 1}


def _recl_in(raw, s, k, f0, d1, rows):
    """V33 보조: 취득 기간 자본-기타 잔액 변동(정상잔액 부호) - 같은 기간 유상 자본 변동 이벤트 순자산 변동액 = 이익잉여금과 주고받은 금액."""
    cap = sum(_n(r[4 + k]) for r in rows if _s(r[3]) == '자본-기타' and len(r) > 4 + k)
    typ = {_s(r[1]): _s(r[3]) for r in rows}
    acq_cap = sum(_n(r[2]) for r in raw.get('취득시 자본') or [] if _s(r[0]) == s and typ.get(_s(r[1])) == '자본-기타')
    kk = 0
    for r in raw.get('지분변동') or []:
        if _s(r[0]) != s or len(r) < 8:
            continue
        t = _s(r[2]).replace(' ', '').replace('(지배력유지)', '')
        d = _d(r[1])
        if t in _CAP_SIGN and d is not None and f0 <= d <= d1:
            kk += _CAP_SIGN[t] * abs(_n(r[7]))
    return cap - acq_cap - kk


def _fx_explained(R, raw, k, r):
    """내부거래 행의 환산 차이(앞 회사 - 뒤 회사)를 입력 행에서 다시 계산한다. 거래통화 칸이 없거나 장부 환율이 입력 환율 범위 밖이면 0."""
    a, b = _r0(_n(r[3])), _r0(_n(r[6]))
    if len(r) < 11 or not _s(r[8]) or not _s(r[9]) or not _s(r[10]) or a == b:
        return 0
    ccy, fa, fb = _s(r[8]).upper(), _n(r[9]), _n(r[10])
    if ccy == R['meta']['pres'] or not fa or not fb:
        return 0
    qs = [x[w] for (c, kk, _), x in _rates(raw).items() if c == ccy and kk in (k, k - 1) for w in ('close', 'avg') if x[w]]
    q1, q2 = _n(r[3]) / fa, _n(r[6]) / fb
    if not qs or min(q1, q2) < 0.95 * min(qs) or max(q1, q2) > 1.05 * max(qs):
        return 0
    return a - b if abs(fa - fb) < 0.005 else _r0(fb * q1 - _n(r[6]))


def v34(R, raw, add):
    for P in R['periods']:
        k, lab = P['k'], P['label']
        fxd = sum(_fx_explained(R, raw, k, r) for r in raw.get('채권채무') or [] if _k(r[0]) == k)
        fxd -= sum(_fx_explained(R, raw, k, r) for r in raw.get('수익비용') or [] if _k(r[0]) == k)
        gfx = sum(e['amt'] for e in P['entries'] if e['kind'] == '내부거래' and e.get('ic') == 'FXD')
        if fxd or gfx:
            add(k, 'V34', f'{lab} 내부거래 환산 차이 = 거래통화 금액과 장부 환율 독립 재계산', gfx - fxd, abs(gfx - fxd) < 0.5)
        exp = {}
        n = 0
        for r in raw.get('채권채무') or []:
            if _k(r[0]) != k:
                continue
            n += 1
            exp[_s(r[5])] = exp.get(_s(r[5]), 0) + _r0(_n(r[6]))
            exp[_s(r[2])] = exp.get(_s(r[2]), 0) - _r0(_n(r[3]))
        for r in raw.get('수익비용') or []:
            if _k(r[0]) != k:
                continue
            n += 1
            exp[_s(r[2])] = exp.get(_s(r[2]), 0) + _r0(_n(r[3]))
            exp[_s(r[5])] = exp.get(_s(r[5]), 0) - _r0(_n(r[6]))
        got = {}
        for e in P['entries']:
            if e['kind'] == '내부거래' and e.get('ic') in ('BS', 'PL'):
                got[e['acct']] = got.get(e['acct'], 0) + e['amt']
        if not n and not got:
            continue
        bad = {a: got.get(a, 0) - v for a, v in exp.items() if abs(got.get(a, 0) - v) >= 0.5}
        bad.update({a: v for a, v in got.items() if a not in exp and abs(v) >= 0.5})
        add(k, 'V34', f'{lab} 내부거래 상계 계정별 순액 = 02 채권채무·수익비용 {n}행 독립 재계산', sum(abs(v) for v in bad.values()), not bad,
            note='; '.join(f'{a} {v:+,.0f}' for a, v in list(bad.items())[:6]))


def v35(R, raw, add):
    meta = R['meta']
    parent = meta['parent']
    for P in R['periods']:
        k, lab = P['k'], P['label']
        scope = set(P['scope'])
        rows = [r for r in raw.get('미실현_재고') or [] if _k(r[0]) == k]
        ent = [e for e in P['entries'] if e['kind'] == '미실현재고']
        if not rows and not ent:
            continue
        if any(e['blk'] not in scope for e in ent) or any('disp' in (P['info'].get(s) or {}) for s in P['scope'][1:]):
            add(k, 'V35', f'{lab} 미실현 재고 독립 재계산 생략(처분 종속기업 관련 미실현 이월 또는 처분 기간)', '', False, level='INFO')
            continue
        keyed = {}
        for r in rows:
            seller, buyer = _s(r[1]), _s(r[2])
            if not all(x == parent or x in scope for x in (seller, buyer)):
                continue
            keyed[(seller, buyer, _s(r[5]), _s(r[6]))] = _r0(_n(r[3]) * _n(r[4])) - (_r0(_n(r[9])) if len(r) > 9 else 0)     # 같은 키 행은 마지막 행(입력 규약). 중복 평가충당금 차감(M20)
        exp = {}
        n = len(keyed)
        for (_, _, a, _), u in keyed.items():
            exp[a] = exp.get(a, 0) - u
        got = {}
        accts = set(exp) | {_s(r[5]) for r in rows}
        for e in ent:
            if e['acct'] in accts:
                got[e['acct']] = got.get(e['acct'], 0) + e['amt']
        bad = {a: got.get(a, 0) - exp.get(a, 0) for a in accts if abs(got.get(a, 0) - exp.get(a, 0)) >= 0.5}
        add(k, 'V35', f'{lab} 미실현 재고 제거 누계(재고 계정) = - 기말 내부매입 재고 x 이익률 {n}행 독립 재계산',
            sum(abs(v) for v in bad.values()), not bad, note='; '.join(f'{a} {v:+,.0f}' for a, v in bad.items()))


def _payers(meta, s, tag):
    if tag == '종속처분대가':
        return {meta['parent']}
    hs = meta['co'][s].get('holders')
    if hs and meta.get('structure'):
        return {h['h'] for h in hs if h.get('kind') in ('acq', 'pre')}
    return {meta['parent']}


def v44(R, raw, add):
    """V44 연결 현금흐름표 줄별 연결범위 재분류(순액만 맞고 줄이 틀린 경우를 잡는다).

    01_회사별 CF 시트의 연결태그 종속취득대가·종속처분대가 행을 대상회사별로 직접 읽어(대상회사 공란은 그 지급회사에서 대상회사 지정 행이 없는
    첫 대상 종속기업) 줄별 연결범위 조정 기대값을 만든다.
      원래 줄(항목) 연결범위 조정 = - 그 줄의 태그 행 합(표시통화)
      종속기업 취득 순현금 줄 = Σ (대상 종속기업 태그 행 합 + 취득 종속기업 현금(입력 기초현금 x 취득일 환율)) + 자본화 취득관련원가(태그 행이 있을 때)
      종속기업 처분 순현금 줄 = Σ (대상 종속기업 태그 행 합 - 처분 종속기업 현금)
    엔진 현금흐름 줄의 연결범위 칸을 항목명별로 더해 대사한다. 차이 줄 이름을 note 에 적는다."""
    meta = R['meta']
    st = raw.get('settings') or {}
    nm_acq = _s(st.get('CF항목 종속기업 취득')) or '종속기업 취득으로 인한 순현금흐름'
    nm_disp = _s(st.get('CF항목 종속기업 처분')) or '종속기업 처분으로 인한 순현금흐름'
    for P in R['periods']:
        cf = P['cf']
        if cf.get('omitted'):
            continue
        k, lab = P['k'], P['label']
        f0, d1 = _d(P['fy_start']), _d(P['date'])
        subs = {'종속취득대가': [s for s in P['scope'][1:] if (_d(meta['co'][s].get('acq')) or d1) >= f0],
                '종속처분대가': [s for s in P['scope'][1:] if 'disp' in (P['info'].get(s) or {})]}
        rows = [r for r in raw.get('CF') or [] if _k(r[1]) == k and _s(r[0]) in P['scope'] and len(r) > 6
                and _s(r[6]) in ('종속취득대가', '종속처분대가')]
        exp = {}
        amb = []

        def put(item, v):
            exp[item] = exp.get(item, 0) + v
        for tag, ss in subs.items():
            named = {(_s(r[0]), _s(r[7]) if len(r) > 7 else '') for r in rows if _s(r[6]) == tag and len(r) > 7 and _s(r[7])}
            by_s = {}
            for r in rows:
                if _s(r[6]) != tag:
                    continue
                code, tg = _s(r[0]), (_s(r[7]) if len(r) > 7 else '')
                if tg:
                    s_ = tg if tg in ss and code in _payers(meta, tg, tag) else None
                else:
                    cand = [x for x in ss if code in _payers(meta, x, tag) and (code, x) not in named]
                    s_ = cand[0] if cand else None
                    if len(cand) > 1:
                        amb.append(f'{code} {_s(r[4])}')
                if s_ is None:
                    continue
                ra = (cf['cos'].get(code) or {}).get('ra', 1.0)
                x = _r0(_n(r[5]) * ra)
                put(_s(r[4]), -x)
                by_s.setdefault(s_, []).append(x)
            for s_ in ss:
                xs = by_s.get(s_)
                if tag == '종속취득대가':
                    co = meta['co'][s_]
                    oc = sum(_n(r[5]) for r in raw.get('CF') or [] if _k(r[1]) == k and _s(r[0]) == s_ and _s(r[2]) == '기초현금')
                    cash = _r0(oc * (co.get('acq_rate') or 1.0)) if co.get('foreign') else _r0(oc)
                    pi = P['info'].get(s_) or {}
                    put(nm_acq, sum(xs or [0]) + cash + (pi.get('acq_cost_paid', pi.get('acq_cost', 0)) if xs else 0))
                else:
                    put(nm_disp, sum(xs or [0]) - (cf.get('close_cos') or {}).get(s_, 0))
        if not exp:
            continue
        got = {}
        for ln in cf['lines']:
            if ln['item'] in exp:
                got[ln['item']] = got.get(ln['item'], 0) + ln['scope']
        bad = {it: got.get(it, 0) - v for it, v in exp.items() if abs(got.get(it, 0) - v) >= 0.5}
        add(k, 'V44', f'{lab} 현금흐름 줄별 연결범위 재분류 = 01 CF 연결태그 행 대상회사별 독립 재계산({len(exp)}줄)',
            sum(abs(v) for v in bad.values()), not bad, note='; '.join(f'{it} {v:+,.0f}' for it, v in list(bad.items())[:6]))
        if amb:
            add(k, 'V44', f'{lab} 연결태그 행 대상회사 공란, 같은 기간 대상 후보 둘 이상(첫 후보에 배정): ' + ', '.join(amb[:4]), len(amb), False,
                level='REVIEW')


def v19_input(R, raw, add):
    """지분변동 시트의 단계취득 대체손익(35·36번째 칸)과 유상증자 신주발행비 총액(34번째 칸)을 입력 잔액·분개와 대사."""
    rows = raw.get('지분변동') or []
    meta = R['meta']
    parent = meta.get('parent') or next((c for c, x in meta['co'].items() if x.get('role') == '지배'), None)
    for r in rows:
        r = list(r) + [None] * (36 - len(r))
        s, typ, d = _s(r[0]), _s(r[2]).replace(' ', ''), _d(r[1])
        if typ == '단계취득' and _s(r[34]) != '':
            g, acct = _n(r[34]), _s(r[35])
            for P in R['periods']:
                if not (d and _d(P['fy_start']) <= d <= _d(P['date'])):
                    continue
                k, lab = P['k'], P['label']
                bal = [x for x in _bal_rows(raw, parent) if _s(x[1]) == acct]
                if bal and 4 + k < len(bal[0]):
                    t = _s(bal[0][3])
                    v = _n(bal[0][4 + k]) * (1 if t == '수익' else -1 if t == '비용' else 0)
                    if t in ('수익', '비용'):
                        add(k, 'V19', f'{lab} {s} 단계취득 지배기업 장부 대체손익(입력) = 지배기업 잔액 {acct}', round(v - g, 2), abs(v - g) < 0.5,
                            level='REVIEW', note='계정을 다른 거래와 함께 쓰면 차이가 날 수 있음. 금액 확인')
                got = sum(e['amt'] for e in P['entries'] if e['blk'] == s and e['kind'] == '단계취득' and e['acct'] == acct)
                add(k, 'V19', f'{lab} {s} 단계취득 대체손익 제거 줄 = 입력 대체손익(독립 대사)', round(got - _r0(g), 2), abs(got - _r0(g)) < 0.5)
        if typ == '유상증자' and _s(r[33]) != '':
            C, K, X = abs(_n(r[5])), abs(_n(r[7])), abs(_n(r[33]))
            for P in R['periods']:
                if d and _d(P['fy_start']) <= d <= _d(P['date']) and C > K + X + 0.5:
                    add(P['k'], 'V19', f'{P["label"]} {s} 유상증자 지배기업 대가 {C:,.0f} 이 발행 총액(순자산 변동 {K:,.0f} + 발행비 {X:,.0f})보다 큼',
                        round(C - K - X, 2), False, level='REVIEW', note='신주발행비 총액·순자산 변동액 입력 확인(해외는 기능통화 순자산 변동액)')


def v05_sep_imp(R, raw, add):
    """회사 시트 24번째 칸(지배기업 장부 종속기업투자 손상차손 계정)이 있는 종속기업: 엔진 별도손상환원 당기 분개의 그 계정 순액
    = - 지배기업 잔액 그 계정 기준일 금액(손상 +, 환입 -)을 입력 시트에서 직접 다시 읽어 대사. 계정 행이 없으면 FAIL."""
    meta = R['meta']
    parent = meta.get('parent') or next((c for c, x in meta['co'].items() if x.get('role') == '지배'), None)
    for c in raw.get('회사') or []:
        c = list(c) + [None] * (25 - len(c))
        s, acct = _s(c[0]), _s(c[23])
        if not acct:
            continue
        bal = [x for x in _bal_rows(raw, parent) if _s(x[1]) == acct]
        for P in R['periods']:
            if s not in P['scope']:
                continue
            k, lab = P['k'], P['label']
            if not bal:
                add(k, 'V05', f'{lab} {s} 별도 투자주식 손상차손 계정 {acct} 이 지배기업 잔액에 없음', 1, False)
                continue
            t = _s(bal[0][3])
            v = _n(bal[0][4 + k]) if 4 + k < len(bal[0]) else 0
            exp = -_r0(v * (1 if t == '비용' else -1))
            got = sum(e['amt'] for e in P['entries'] if e['blk'] == s and e['kind'] == '별도손상환원' and e['acct'] == acct)
            add(k, 'V05', f'{lab} {s} 별도 투자주식 손상 되돌림 = - 지배기업 잔액 {acct}(독립 대사)', round(got - exp, 2), abs(got - exp) < 0.5)


def checks(R, inp, add):
    raw = load(inp)
    if raw is None:
        add(-1, 'V32', '입력 폴더 미지정: 입력 대사(V32~V35) 생략', '', False, level='INFO')
        return
    v32(R, raw, add)
    v33(R, raw, add)
    v34(R, raw, add)
    v35(R, raw, add)
    v44(R, raw, add)
    v19_input(R, raw, add)
    v05_sep_imp(R, raw, add)
