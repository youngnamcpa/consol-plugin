# -*- coding: utf-8 -*-
"""지배기업 장부의 종속기업 투자주식이 지분법이면 연결조정에서 지분법 금액을 걷어내 원가로 되돌린다(분개 종류 지분법환원).

그 다음 투자자본상계는 원가법 장부와 같은 절차(consol_entries.acquisition, 개시 이월)를 그대로 쓴다.
일반기업회계기준(지배기업 개별재무제표 지분법)과 K-IFRS 별도재무제표 지분법 선택(제1027호 문단 10)에 같은 분개를 쓴다.

입력
  00_연결구조 회사 시트  '투자주식 장부 기준(원가/지분법, 공란 = 원가)'
  00_연결구조 지분법 시트  종속기업 x 기준일 행 (HEAD)

분개 (부호: 차변 +)
  개시  차) 이익잉여금 기초 누적 지분법손익 / 대) 이익잉여금 기초 누적 수취배당금(원가법이면 배당금수익으로 이익잉여금에 있었을 금액, 역산)
        차) 지분법자본변동·지분법이익잉여금변동 기초 누계 / 대) 투자주식 (기초 장부금액 - 취득원가)
  당기  차) 지분법손익 당기분(비현금 손익조정, CF 태그) / 대) 배당금수익 당기 수취배당금(원가법 배당수익 인식, CF 태그)
        차) 지분법자본변동·지분법이익잉여금변동 당기 변동 / 대) 투자주식 (당기 장부금액 변동)
  합계 대변 투자주식 = 장부금액 - 취득원가. 이후 투자주식 잔액은 취득원가이고 투자자본상계가 제거한다.
  기초 누적 수취배당금 = 취득원가 + 기초 누적 지분법손익 + 당기 지분법손익 + 지분법자본변동 + 지분법이익잉여금변동 - 장부금액 - 당기 수취배당금
  지분법환원 분개는 기준일마다 지배기업 장부에서 새로 만들므로 다음 연도 개시분개로 이월하지 않는다.
  처분 기간: 처분일 장부금액 = 기초 장부금액(직전 회계연도말 이월) + 당기 변동. 환원한 (장부금액 - 원가)는 처분 블록이 처분손익으로 걷는다.
"""
from consol_common import r0, s_, n_
from consol_policy import BASIS_COST, BASIS_EQUITY

KIND = '지분법환원'
COMPANY_BASIS_COL = 20      # 회사 시트 21번째 칸(0부터 20)
SHEET = '지분법'
HEAD = ['회사코드(종속)', '기준일 번호', '투자주식 장부금액(기말, 공란 = 지배기업 잔액의 투자주식 계정)', '취득원가(공란 = 회사 시트 취득대가)',
        '기초 누적 지분법손익(지배기업 이익잉여금 반영분, 공란 = 직전 회계연도말 이월)', '당기 지분법손익(이익 +)',
        '지분법자본변동 누계(기초, 공란 = 직전 회계연도말 이월)', '지분법자본변동 누계(기말)',
        '지분법이익잉여금변동 누계(기초, 공란 = 직전 회계연도말 이월)', '지분법이익잉여금변동 누계(기말)',
        '지분법손익 계정', '지분법자본변동 계정', '지분법이익잉여금변동 계정(공란 = 이익잉여금 계정)', '비고']
DEFAULT_PL = ('지분법손익', '지분법이익')
DEFAULT_CEQ = '지분법자본변동'
DEFAULT_DIV = '배당금수익'


def _blank(v):
    return v is None or s_(v) == ''


def norm_basis(v):
    t = s_(v).replace(' ', '')
    if not t:
        return None
    if t.startswith('지분법'):
        return BASIS_EQUITY
    if t.startswith('원가'):
        return BASIS_COST
    return False


def parse(raw, m):
    """회사 시트 장부 기준과 지분법 시트를 읽는다. 결함은 m.errors. 결과 m.eqm_basis, m.eqm."""
    m.eqm_basis = {}
    m.eqm = {}
    for r in raw.get('회사', []):
        code = s_(r[0])
        if not code or code == m.parent or code not in m.co:
            continue
        v = r[COMPANY_BASIS_COL] if len(r) > COMPANY_BASIS_COL else None
        b = norm_basis(v)
        if b is False:
            m.errors.append(f'회사 {code}: 투자주식 장부 기준 "{s_(v)}" 는 원가 또는 지분법이어야 함')
            continue
        if b:
            m.eqm_basis[code] = b
    rows = {}
    for r in raw.get(SHEET, []):
        code = s_(r[0])
        k = int(n_(r[1])) - 1
        if not code:
            continue
        if code not in m.co or code == m.parent:
            m.errors.append(f'지분법: 종속기업이 아닌 회사코드 {code}')
            continue
        if not (0 <= k < m.K):
            m.errors.append(f'지분법: {code} 기준일 번호 {s_(r[1])} 가 설정 기준일 밖')
            continue
        if m.eqm_basis.get(code) != BASIS_EQUITY:
            m.errors.append(f'지분법: {code} 는 회사 시트 투자주식 장부 기준이 지분법이 아님(지분법 시트 입력은 지분법 장부 종속기업만)')
            continue
        if (code, k) in rows:
            m.errors.append(f'지분법: {code} 기준일{k + 1} 행 중복')
            continue
        rows[(code, k)] = dict(
            book=None if _blank(r[2]) else n_(r[2]), cost=None if _blank(r[3]) else n_(r[3]),
            cum_open=None if _blank(r[4]) else n_(r[4]), pl=n_(r[5]),
            ceq_open=None if _blank(r[6]) else n_(r[6]), ceq=n_(r[7]),
            req_open=None if _blank(r[8]) else n_(r[8]), req=n_(r[9]),
            acct_pl=s_(r[10]), acct_ceq=s_(r[11]), acct_req=s_(r[12]) or m.A['RE'], memo=s_(r[13]))
    for s, b in m.eqm_basis.items():
        if b != BASIS_EQUITY:
            continue
        c = m.co[s]
        shared = [x for x, bb in m.eqm_basis.items() if bb == BASIS_EQUITY and x != s and m.co[x]['inv_acct'] == c['inv_acct']]
        m.eqm[s] = {}
        for k, d in enumerate(m.dates):
            if (c['acq'] and c['acq'] > d) or (c['disp'] and c['disp'] < m.fy_start[k]):
                continue
            x = rows.get((s, k))
            if x is None:
                m.errors.append(f'지분법: {s} 기준일{k + 1} 행 없음(투자주식 장부 기준 지분법인 종속기업은 기준일마다 입력)')
                continue
            if x['book'] is None and shared:
                m.errors.append(f'지분법: {s} 투자주식 계정 {c["inv_acct"]} 을 다른 지분법 종속기업({", ".join(shared)})과 같이 써서 '
                                f'기준일{k + 1} 장부금액 칸 필수')
            if not x['acct_pl']:
                x['acct_pl'] = next((a for a in DEFAULT_PL if a in m.acc), DEFAULT_PL[0])
            if not x['acct_ceq']:
                x['acct_ceq'] = DEFAULT_CEQ
            for a, amt in ((x['acct_pl'], x['pl']), (x['acct_ceq'], x['ceq'] or x['ceq_open'] or 0),
                           (x['acct_req'], x['req'] or x['req_open'] or 0)):
                if amt and a not in m.acc:
                    m.errors.append(f'지분법: {s} 기준일{k + 1} 계정 {a} 이 잔액 계정에 없음')
            m.eqm[s][k] = x
        # 원가 환원 분개가 배당금수익을 다시 만든다. 지분법 장부에는 배당금수익 계정이 없을 수 있다
        for k in range(m.K):
            for e in m.div[k]:
                if e['payer'] == s and not e['acct'] and e['parent']:
                    # 지분법 장부에는 배당금수익이 없다. 원가 환원과 배당 제거가 서로 지우는 중간 계정이라 기본 이름을 쓴다
                    e['acct'] = DEFAULT_DIV
                if e['payer'] == s and e['acct'] and e['acct'] not in m.acc:
                    m.ensure(e['acct'], '수익', e['acct'])


def _opening(P, s, x, key, close_key):
    """기초 값: 입력 > 직전 회계연도말 상태(같은 실행 또는 04_전기연결 이월) > 취득 회계연도 0 > 기말과 같다고 가정."""
    m = P.m
    if x[key] is not None:
        return x[key], '입력'
    prev = (((P.st or {}).get('subs') or {}).get(s) or {}).get('eqm')
    if prev is not None and key in prev:
        return prev[key], '이월'
    if m.co[s]['acq'] >= P.F:
        return 0, '취득 회계연도'
    v = 0 if key == 'cum_open' else x[close_key]
    m.assumptions.append(('지분법', f'{s} 기준일{P.k + 1}', f'{HEAD[{"cum_open": 4, "ceq_open": 6, "req_open": 8}[key]]} 미입력, '
                          + ('0 으로 가정' if key == 'cum_open' else '기말과 같다고 가정(당기 변동 없음)'), v))
    m.requests.append((f'{s} 기준일{P.k + 1} 지분법 기초 누계', '00_연결구조 지분법 시트 기초 칸 공란, 전기 이월 없음'))
    return v, '가정'


def unwind(P, s, tag_open, tag_cur):
    """지분법 장부 종속기업 s 의 기준일 P.k 원가 환원 분개. 처분 기간은 처분일 장부금액(기초 이월 + 당기 변동)으로 환원."""
    m = P.m
    x = (m.eqm.get(s) or {}).get(P.k)
    if x is None:
        return
    c = m.co[s]
    disposed = bool(m.disposed_at.get((s, P.k)))
    book = x['book'] if x['book'] is not None else m.bal[m.parent][P.k].get(c['inv_acct'], 0)
    cost = x['cost'] if x['cost'] is not None else c['cons']
    cum_open, src_c = _opening(P, s, x, 'cum_open', None)
    ceq_open, src_e = _opening(P, s, x, 'ceq_open', 'ceq')
    req_open, src_r = _opening(P, s, x, 'req_open', 'req')
    pl, ceq, req = x['pl'], x['ceq'], x['req']
    div = sum(d['parent'] for d in m.div[P.k] if d['payer'] == s)
    div_acct = next((d['acct'] for d in m.div[P.k] if d['payer'] == s and d['acct']), '')
    if disposed:
        # 처분 기간: 지배기업 장부는 처분일 지분법 장부금액으로 처분손익을 냈다. 기초 장부금액(직전 회계연도말 이월)부터
        # 처분일 장부금액 = 기초 + 당기 지분법손익 + 자본변동 - 수취배당. 같은 환원 분개로 투자주식에 남긴 (처분일 장부금액 - 원가)를
        # 처분 블록(consol_entries.disposal)이 걷어 연결 처분손익에 더한다(원가 기준 처분손익)
        prev = (((P.st or {}).get('subs') or {}).get(s) or {}).get('eqm') or {}
        if 'book' not in prev:
            m.errors.append(f'지분법: {s} 처분 기간 기초 지분법 장부금액 없음(직전 회계연도말 기준일을 같이 입력하거나 04_전기연결 이월 필요)')
            return
        book_open = prev['book']
        book = book_open + pl + (ceq - ceq_open) + (req - req_open) - div
        cum_div_open = cost + cum_open + ceq_open + req_open - book_open
    else:
        cum_div_open = cost + cum_open + pl + ceq + req - book - div
    memo = f'{c["name"]} 지분법 장부금액 원가 환원(지배기업 장부 지분법 금액 제거)'
    RE = m.A['RE']
    inv = c['inv_acct']
    o = [(RE, r0(cum_open), '기초 누적 지분법손익 제거'),
         (RE, -r0(cum_div_open), '기초 누적 수취배당금(원가법 배당수익) 이익잉여금 환원, 역산'),
         (x['acct_ceq'], r0(ceq_open), '지분법자본변동 기초 누계 제거'),
         (x['acct_req'], r0(req_open), '지분법이익잉여금변동 기초 누계 제거')]
    o.append((inv, -sum(v for _, v, _ in o), '투자주식 기초 장부금액 - 취득원가'))
    for a, v, sub in o:
        P.add(s, '개시', KIND, memo, a, v, sub, tag=tag_open)
    cur = [(x['acct_pl'], r0(pl), '당기 지분법손익 제거(비현금 손익조정)', x['acct_pl'])]
    if div:
        if not div_acct:
            m.errors.append(f'배당: {s} 배당금수익 계정 공란(지분법 장부 원가 환원에 필요)')
        else:
            cur.append((div_acct, -r0(div), '당기 수취배당금 원가법 배당수익 인식', m.cfname.get('배당금수익 조정')))
    cur.append((x['acct_ceq'], r0(ceq) - r0(ceq_open), '지분법자본변동 당기 변동 제거', None))
    cur.append((x['acct_req'], r0(req) - r0(req_open), '지분법이익잉여금변동 당기 변동 제거', None))
    cur.append((inv, -sum(v for _, v, _, _ in cur), '투자주식 당기 장부금액 변동', None))
    for a, v, sub, cf in cur:
        P.add(s, '당기', KIND, memo, a, v, sub, tag=tag_cur, cf=cf)
    if cum_div_open < -max(m.tol, 0.5):
        P.checks.append((f'{s} 지분법: 역산한 기초 누적 수취배당금이 음수(장부금액, 취득원가, 누계 입력 확인)', cum_div_open, 'REVIEW'))
    P.info[s]['eqm'] = dict(book=book, cost=cost, cum_open=cum_open, pl=pl, ceq_open=ceq_open, ceq=ceq, req_open=req_open, req=req,
                            div=div, cum_div_open=cum_div_open, unwind=book - cost, src=dict(cum=src_c, ceq=src_e, req=src_r),
                            disposed=disposed)


def close_state(P, s):
    """다음 회계연도 기초로 넘길 지분법 누계 (연결이월 JSON 의 subs.<s>.eqm)."""
    q = P.info[s].get('eqm')
    if not q:
        return None
    if q.get('disposed'):
        return None
    return dict(cum_open=q['cum_open'] + q['pl'], ceq_open=q['ceq'], req_open=q['req'], book=q['book'])
