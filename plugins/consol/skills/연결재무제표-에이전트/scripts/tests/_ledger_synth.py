# -*- coding: utf-8 -*-
"""합성 원천 자료 생성기(원천 스캔 테스트 공용, 표준 라이브러리 + openpyxl).

엔진 입력(spec: synth_random.gen 의 spec 또는 cases/<사례>/input/*.json 을 합친 dict)에서 한 회계연도의
회사별 분개장·시산표·거래처 목록·거래처별 잔액명세·투자주식 명세·주주명부를 거꾸로 만든다.
스캔 결과를 원래 입력(정답)과 대조하는 데 쓴다.

  man_path, truth = build(spec, out_dir, K=None, seed=0, formats=None, timing=True)
    K        기준일 번호(1부터, 공란 = 마지막). 기초 = K-1 기준일 잔액(없으면 0).
    formats  {회사코드: (분개 형식, 시산표 형식)}. 분개 형식
               A1  한 줄 완결형(제목 블록, 전표번호 기간 내 유일, 거래처코드·명·사업자번호, 하단 합계 줄, 반복 머리글)
               A1D 날마다 번호가 다시 시작하는 전표(일자 YYYYMMDD 문자, 구분 차변/대변, 하단 '합계 ( 건수 : n )')
               A2  채움형(첫 줄에만 일자·번호, 거래처는 '계정 - 거래처' 보조계정 안에만)
               B1  계정별원장(위 숫자 합계 줄, 계정코드·계정명·날짜·적요·코드·거래처명·사업자번호·차변·대변·잔액, 전기이월·월계·누계 줄)
               M   거래처 칸 없음(거래처가 적요 안에만)
             시산표 형식 D1 좌우 대칭 합계잔액시산표(계층 머리, 글자 사이 공백, 합계 칸은 전기이월 포함), D2 계정잔액표(기초·당기·기말 2단 머리)
             공란이면 회사 순서대로 A1, A1D, A2, B1, M 과 D1, D2 를 돌려 쓴다.
    timing   첫 내부 매출 한 건을 판매회사만 기말일에 한 번 더 인식(시점차이 잡음)
  truth 주요 키
    companies {코드: dict(이름, 영문, 사업자번호, 구분)}, formats, 기준일, 시작일
    tb {코드: {원천 계정 정규화명: (기초, 기말)}}  차변 +
    jnet {코드: {원천 계정 정규화명: [차변 합, 대변 합]}}, nlines {코드: 줄 수}, specials {코드: {'감가상각누계액': n, ...}}
    ic_party {장부: {거래처코드: 대상회사}}  거래처 칸이 있는 장부의 연결회사 거래처(지점 코드·영문명 포함)
    similar {장부: [거래처코드]}  연결회사와 비슷한 이름의 외부 거래처(확정되면 안 됨)
    memo_books [장부], memo_targets {장부: {대상회사}}
    party_close {장부: {(원천 계정 정규화명, 거래처명): 기말}}  거래처별 잔액명세 정답(정상잔액 양수)
    ic_bal, ic_pl, div, ppe  당기 정답 행(spec 그대로), timing [dict(판매, 매입, 금액, 일자)]
    acct_cat {원천 계정명: 기대 범주}, acct_map {원천 계정 정규화명: spec 계정명}
"""
import datetime as dt
import json
import os
import random
from collections import defaultdict, OrderedDict

import openpyxl

NAMES = [('알파소재', 'ALPHA MATERIALS'), ('베타정밀', 'BETA PRECISION'), ('감마물산', 'GAMMA TRADING'), ('델타테크', 'DELTA TECH'),
         ('엡실론바이오', 'EPSILON BIO'), ('제타산업', 'ZETA INDUSTRY'), ('에타전자', 'ETA ELECTRONICS'), ('세타화학', 'THETA CHEMICAL')]
EXTERNAL = ['서진상사', '한결물류', '누리유통', '다솜기계', '보람전기', '청솔건설', '하늘식품', '미래포장', '은하통상', '나래부품']
FORMATS = ['A1', 'A1D', 'A2', 'B1', 'M']
SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
ALT = {'매출채권': '외상매출금', '매입채무': '외상매입금', '이익잉여금': '이월이익잉여금', '현금': '보통예금', '차입금': '단기차입금', '매출': '상품매출'}
CODE = {'현금': '10300', '보통예금': '10300', '매출채권': '10800', '외상매출금': '10800', '단기대여금': '11400', '재고자산': '14600',
        '공정가치금융자산': '17800', '종속기업투자': '18100', '관계기업투자': '18200', '유형자산': '20600', '감가상각누계액': '20700',
        '매입채무': '25100', '외상매입금': '25100', '차입금': '26000', '단기차입금': '26000', '자본금': '33100', '이익잉여금': '37500',
        '이월이익잉여금': '37500', '금융자산평가이익': '39400', '매출': '40100', '상품매출': '40100', '매출원가': '45100',
        '판매관리비': '82900', '감가상각비': '81800', '이자수익': '90100', '배당금수익': '90300', '유형자산처분이익': '91400',
        '종속기업투자처분이익': '91600', '이자비용': '93100', '법인세비용': '99800', '잡자산': '19900'}
CAT = {'현금': '현금', '보통예금': '현금', '매출채권': '매출채권', '외상매출금': '매출채권', '단기대여금': '대여금', '재고자산': '재고자산',
       '공정가치금융자산': '금융자산', '종속기업투자': '투자주식', '관계기업투자': '투자주식', '유형자산': '유형자산', '감가상각누계액': '감가상각누계액',
       '매입채무': '매입채무', '외상매입금': '매입채무', '차입금': '차입금', '단기차입금': '차입금', '자본금': '자본금', '이익잉여금': '이익잉여금',
       '이월이익잉여금': '이익잉여금', '금융자산평가이익': '기타포괄손익누계액', '매출': '매출', '상품매출': '매출', '매출원가': '매출원가',
       '판매관리비': '판매관리비', '감가상각비': '감가상각비', '이자수익': '이자수익', '배당금수익': '배당금수익', '유형자산처분이익': '유형자산처분이익',
       '종속기업투자처분이익': '투자주식처분이익', '이자비용': '이자비용', '법인세비용': '법인세비용'}
_EXTRA_CODE = {}


def _code(a):
    """계정코드: 사전에 없으면 계정마다 다른 코드를 붙인다."""
    if a in CODE:
        return CODE[a]
    if a not in _EXTRA_CODE:
        _EXTRA_CODE[a] = str(19001 + len(_EXTRA_CODE))
    return _EXTRA_CODE[a]


PARTY_ACCTS = ('매출채권', '매입채무', '단기대여금', '차입금', '미수금', '미지급금')
RECV = ('매출채권', '단기대여금', '미수금')
D = dt.date


def spec_from_case(case_dir):
    """cases/<사례>/input/*.json 을 합쳐 spec 하나로."""
    sp = {}
    inp = os.path.join(case_dir, 'input')
    for f in sorted(os.listdir(inp)):
        if f.endswith('.json'):
            sp.update(json.load(open(os.path.join(inp, f), encoding='utf-8')))
    return sp


def _brn(i):
    return f'{110 + i * 7:03d}81{12345 + i * 1111:05d}'


def _fmt_brn(b):
    return f'{b[:3]}-{b[3:5]}-{b[5:]}'


def _split(amount, k, r):
    """양의 정수 금액을 k 조각으로(합 = 금액)."""
    if amount <= 0:
        return []
    k = max(1, min(k, amount // 1000 if amount >= 1000 else 1))
    if k == 1:
        return [amount]
    unit = 1000 if amount % 1000 == 0 else 1
    q = amount // unit
    cuts = sorted(r.sample(range(1, q), k - 1)) if q > k else list(range(1, k))
    parts = [(b - a) * unit for a, b in zip([0] + cuts, cuts + [q])]
    return [p for p in parts if p > 0]


class Book:
    def __init__(self, code, idx, fmt, tbfmt, variant):
        self.code, self.idx, self.fmt, self.tbfmt, self.variant = code, idx, fmt, tbfmt, variant
        self.open, self.close, self.kind = OrderedDict(), OrderedDict(), {}
        self.vouchers = []          # (date, [(acct, dr, cr, party, memo)])
        self.moved = defaultdict(int)
        self.pmoved = defaultdict(int)  # (acct, party) -> 차변 + 이동
        self.popen = {}             # (acct, party) -> 기초(차변 +)
        self.plug = None

    def post(self, date, lines):
        assert sum(x[1] - x[2] for x in lines) == 0, lines
        lines = [x for x in lines if x[1] or x[2]]
        if not lines:
            return
        self.vouchers.append((date, lines))
        for a, dr, cr, party, _ in lines:
            self.moved[a] += dr - cr
            if party is not None:
                self.pmoved[(a, party)] += dr - cr


def build(spec, out_dir, K=None, seed=0, formats=None, timing=True):
    r = random.Random(seed)
    st = spec['설정']
    dates = [st[f'기준일{i}'] for i in range(1, 7) if st.get(f'기준일{i}')]
    K = K or len(dates)
    end = D.fromisoformat(str(dates[K - 1])[:10])
    start = (D.fromisoformat(str(dates[K - 2])[:10]) + dt.timedelta(days=1)) if K >= 2 else D(end.year, 1, 1)
    if (end - start).days > 400 or (end - start).days < 20:
        start = D(end.year, 1, 1) if end.month == 12 else D(end.year - 1, end.month, end.day) + dt.timedelta(days=1)
    after = str(st.get('잔액 기준(마감전/마감후)') or '') == '마감후'
    cos = [row for row in spec['회사'] if row[2] in ('지배', '종속')]
    codes = [row[0] for row in cos]
    names = {c: NAMES[i % len(NAMES)] for i, c in enumerate(codes)}
    brns = {c: _brn(i) for i, c in enumerate(codes)}
    kinds = {row[0]: row[2] for row in cos}
    books = OrderedDict()
    for i, c in enumerate(codes):
        f = (formats or {}).get(c) or (FORMATS[i % len(FORMATS)], 'D1' if i % 2 == 0 else 'D2')
        books[c] = Book(c, i, f[0], f[1], 'alt' if i % 2 == 1 else 'std')
    # ---- 잔액(원천 계정명, 차변 +) ----
    acct_map = {}
    for row in spec.get('잔액') or []:
        c, a, _, typ = row[0], row[1], row[2], row[3]
        if c not in books:
            continue
        b = books[c]
        vals = [int(round(v or 0)) for v in row[4:]]
        sg = SIGN.get(typ, 1)
        cl = sg * (vals[K - 1] if K - 1 < len(vals) else 0)
        op = sg * (vals[K - 2] if K >= 2 and K - 2 < len(vals) else 0)
        src = ALT.get(a, a) if b.variant == 'alt' else a
        acct_map[src] = a
        b.close[src], b.open[src], b.kind[src] = cl, op, typ
    for c, b in books.items():
        pl = [a for a, t in b.kind.items() if t in ('수익', '비용')]
        re_acct = next((a for a, t in b.kind.items() if t == '자본-이익잉여금'), None)
        if pl and re_acct is None:
            re_acct = '이익잉여금'
            b.open[re_acct] = b.close[re_acct] = 0
            b.kind[re_acct] = '자본-이익잉여금'
        if after and re_acct:
            ni_close = -sum(b.close[a] for a in pl)      # 당기순이익(양수 이익)
            b.close[re_acct] += ni_close                 # 마감후 -> 마감전(차변 + 이므로 이익만큼 대변을 줄임)
        if re_acct:
            # 기초: 전기 손익은 이익잉여금으로 마감된 상태
            ni_open = -sum(b.open[a] for a in pl)
            if not after:
                b.open[re_acct] -= ni_open
            for a in pl:
                b.open[a] = 0
        for side in ('open', 'close'):
            d = getattr(b, side)
            s = sum(d.values())
            if s:
                d['잡자산'] = d.get('잡자산', 0) - s
                b.kind['잡자산'] = '자산'
                other = 'close' if side == 'open' else 'open'
                getattr(b, other).setdefault('잡자산', 0)
        # 감가상각누계액 분리(짝수 회사): 유형자산 총액 + 누계액
        if '유형자산' in b.close and b.idx % 2 == 0:
            for side in ('open', 'close'):
                d = getattr(b, side)
                acc = (abs(d['유형자산']) * 3 // 10) // 1000 * 1000
                d['유형자산'] += acc
                d['감가상각누계액'] = -acc
            b.kind['감가상각누계액'] = '자산'
            acct_map['감가상각누계액'] = '유형자산'
        cash = next((a for a in ('현금', '보통예금') if a in b.close), None)
        if cash is None:
            cash = next((a for a, t in b.kind.items() if t == '자산'), None) or '현금'
            if cash not in b.close:
                b.open[cash] = b.close[cash] = 0
                b.kind[cash] = '자산'
        b.plug = cash
    # ---- 거래처 ----
    party_reg = {c: OrderedDict() for c in codes}     # 장부 -> {party_key: (코드, 이름, 사업자번호)}
    ic_party, similar = defaultdict(dict), defaultdict(list)

    def ic_name(book, tgt):
        bi, ti = books[book].idx, codes.index(tgt)
        nm, en = names[tgt]
        if book == codes[0] and tgt == codes[-1] and len(codes) >= 3:
            return f'{en} Co., Ltd.', brns[tgt]
        v = (bi + ti) % 5
        return [(f'㈜{nm}', brns[tgt]), (f'{nm}(주)', brns[tgt]), (f'주식회사 {nm}', brns[tgt]), (f'(주){nm}', brns[tgt]),
                (nm, '')][v]

    def pkey(book, key):
        reg = party_reg[book]
        if key not in reg:
            if key[0] == 'IC':
                nm, bn = ic_name(book, key[1])
                if key[2:]:
                    nm = nm + '(지점)'
            else:
                nm, bn = key[1], key[2] if len(key) > 2 else ''
            reg[key] = (f'C{len(reg) + 1:04d}', nm, bn)
            if key[0] == 'IC':
                ic_party[book][reg[key][0]] = key[1]
        return key

    ext_brn = {n: f'{200 + i:03d}86{50000 + i * 37:05d}' for i, n in enumerate(EXTERNAL)}

    def ext(book):
        n = r.choice(EXTERNAL)
        return pkey(book, ('EXT', n, ext_brn[n]))
    # 비슷한 이름의 외부 거래처: 장부마다 다른 연결회사 이름 + 서비스/산업개발
    for c in codes:
        others = [t for t in codes if t != c]
        if not others:
            continue
        t = others[books[c].idx % len(others)]
        for suf, bn in (('서비스', f'3058{books[c].idx:02d}1111'), ('산업개발', f'3068{books[c].idx:02d}2222')):
            k = pkey(c, ('EXT', names[t][0] + suf, bn))
            similar[c].append(party_reg[c][k][0])
    # ---- 내부거래(당기) ----
    k_rows = lambda sh: [x for x in spec.get(sh) or [] if x and x[0] == K]  # noqa: E731
    k0_rows = lambda sh: [x for x in spec.get(sh) or [] if x and x[0] == K - 1]  # noqa: E731
    ptarget = {}     # (book, acct, party) -> (open, close) 차변 +

    def src_acct(book, a):
        b = books[book]
        s = ALT.get(a, a) if b.variant == 'alt' else a
        return s if s in b.close else None

    def rand_date(m_lo=1, m_hi=12):
        y0 = start
        days = (end - y0).days
        return y0 + dt.timedelta(days=r.randint(0, days))

    for row in k0_rows('채권채무') + k_rows('채권채무'):
        is_open = row[0] == K - 1
        for book, a, amt, other in ((row[1], row[2], row[3], row[4]), (row[4], row[5], row[6], row[1])):
            if book not in books or other not in books:
                continue
            sa = src_acct(book, a)
            if sa is None:
                continue
            sg = 1 if a in RECV or books[book].kind.get(sa) == '자산' else -1
            key = (book, sa, ('IC', other))
            o, cl = ptarget.get(key, (0, 0))
            ptarget[key] = (sg * int(amt), cl) if is_open else (o, sg * int(amt))
    ic_pl = k_rows('수익비용')
    tim = []
    for n, row in enumerate(ic_pl):
        _, rc, ra, amt, ec, ea, eamt = row[:7]
        if rc not in books or ec not in books:
            continue
        sra, sea = src_acct(rc, ra), src_acct(ec, ea)
        if sra is None or sea is None:
            continue
        ar = src_acct(rc, '매출채권') if ra == '매출' else None
        ap = src_acct(ec, '매입채무') if ra == '매출' else None
        for part in _split(int(amt), r.randint(1, 4), r):
            d = rand_date()
            ip, ip2 = pkey(rc, ('IC', ec)), pkey(ec, ('IC', rc))
            desc = '이자' if '이자' in ra else '상품 매출'
            books[rc].post(d, [((ar or books[rc].plug), part, 0, ip, desc), (sra, 0, part, ip, desc)])
            books[ec].post(d, [(sea, part, 0, ip2, desc if desc == '이자' else '상품 매입'), ((ap or books[ec].plug), 0, part, ip2, '매입')])
            for bk, a2, p2, sg in ((rc, ar, ip, 1), (ec, ap, ip2, -1)):
                if a2:
                    ptarget.setdefault((bk, a2, p2), (0, 0))
        if timing and ar and not tim and ra == '매출':
            t = max(1000, int(amt) // 10 // 1000 * 1000)
            ip = pkey(rc, ('IC', ec))
            books[rc].post(end, [(ar, t, 0, ip, '상품 매출 기말 출고'), (sra, 0, t, ip, '상품 매출 기말 출고')])
            o, cl = ptarget.get((rc, ar, ip), (0, 0))
            ptarget[(rc, ar, ip)] = (o, cl + t)
            tim.append(dict(판매=rc, 매입=ec, 금액=t, 일자=end.isoformat(), 계정=ar))
    div = k_rows('배당')
    for row in div:
        _, payer, recv, total, got, acct = row[:6]
        if payer not in books:
            continue
        b = books[payer]
        re_acct = next((a for a, t in b.kind.items() if t == '자본-이익잉여금'), None)
        if not re_acct:
            continue
        d = D(end.year, min(end.month, 4), 15) if end.month >= 4 else end
        lines = [(re_acct, int(total), 0, None, '배당금 지급')]
        if recv in books:
            lines.append((b.plug, 0, int(got), pkey(payer, ('IC', recv)), '배당금 지급'))
            if int(total) - int(got):
                lines.append((b.plug, 0, int(total) - int(got), pkey(payer, ('EXT', '기타주주', '')), '배당금 지급'))
            sa = src_acct(recv, acct or '배당금수익') or src_acct(recv, '배당금수익')
            if sa:
                rb = books[recv]
                rb.post(d, [(rb.plug, int(got), 0, pkey(recv, ('IC', payer)), '배당금 수령'), (sa, 0, int(got), pkey(recv, ('IC', payer)), '배당금 수령')])
        else:
            lines.append((b.plug, 0, int(total), pkey(payer, ('EXT', '기타주주', '')), '배당금 지급'))
        b.post(d, lines)
    ppe = [x for x in spec.get('미실현_유형자산') or [] if x and start <= D.fromisoformat(str(x[1])[:10]) <= end]
    for row in ppe:
        _, dd, sell, buy, price, book_v = row[:6]
        gain_a = row[10] if len(row) > 10 and row[10] else '유형자산처분이익'
        if sell not in books or buy not in books:
            continue
        d = D.fromisoformat(str(dd)[:10])
        s_b, b_b = books[sell], books[buy]
        if '유형자산' not in s_b.close or '유형자산' not in b_b.close or gain_a not in s_b.close:
            continue
        sp_ = pkey(sell, ('IC', buy))
        bp_ = pkey(buy, ('IC', sell))
        gain = int(price) - int(book_v)
        s_b.post(d, [(s_b.plug, int(price), 0, sp_, '설비 매각'), ('유형자산', 0, int(book_v), sp_, '설비 매각'),
                     (gain_a, 0 if gain >= 0 else -gain, gain if gain >= 0 else 0, sp_, '설비 매각')])
        b_b.post(d, [('유형자산', int(price), 0, bp_, '설비 매입'), (b_b.plug, 0, int(price), bp_, '설비 매입')])
    # 거래처 단위 정산: 내부 채권채무 기말 = 정답(없으면 0)
    for (bk, a, p), (o, cl) in ptarget.items():
        b = books[bk]
        pkey(bk, p)
        b.popen[(a, p)] = o
        need = (cl - o) - b.pmoved[(a, p)]
        if need:
            d = rand_date()
            if need > 0:
                b.post(d, [(a, need, 0, p, '정산'), (b.plug, 0, need, p, '정산')])
            else:
                b.post(d, [(b.plug, -need, 0, p, '정산'), (a, 0, -need, p, '정산')])
    for c, b in books.items():
        b.party_accts = {a for a in b.close if a in [ALT.get(x, x) if b.variant == 'alt' else x for x in PARTY_ACCTS]}
        b.party_accts |= {a for (bk, a, _p) in ptarget if bk == c}
    # ---- 나머지 증감: 외부 거래처와 현금 상대 ----
    truth_jnet = {}
    for c, b in books.items():
        for a in list(b.close):
            if a == b.plug:
                continue
            res = (b.close[a] - b.open.get(a, 0)) - b.moved[a]
            if not res:
                continue
            party_acc = a in b.party_accts or b.kind.get(a) in ('수익', '비용')
            for part in _split(abs(res), r.randint(2, 7), r):
                d = rand_date()
                p = ext(c) if party_acc else None
                memo = '1월 계정사용료' if (a == '판매관리비' and d.month == 1) else ('감가상각' if a in ('감가상각누계액', '감가상각비') else '거래')
                if res > 0:
                    b.post(d, [(a, part, 0, p, memo), (b.plug, 0, part, p, memo)])
                else:
                    b.post(d, [(b.plug, part, 0, p, memo), (a, 0, part, p, memo)])
        # 비슷한 이름 외부 거래처 소액 거래(현금 <-> 판매관리비 또는 플러그 계정 내부 이동이라 잔액 불변)
        sga = '판매관리비' if '판매관리비' in b.close else None
        for code_ in similar[c]:
            key = next(k for k, v in party_reg[c].items() if v[0] == code_)
            if sga:
                amt = 1000 * r.randint(1, 9)
                d = rand_date()
                b.post(d, [(sga, amt, 0, key, '용역 대금'), (sga, 0, amt, key, '용역 대금 정정')])
        assert b.close[b.plug] - b.open.get(b.plug, 0) == b.moved[b.plug], (c, b.plug)
        b.vouchers.sort(key=lambda v: v[0])
    # ---- 파일 쓰기 ----
    os.makedirs(out_dir, exist_ok=True)
    man = dict(기준일=end.isoformat(), 시작일=start.isoformat(), 자료=[])
    truth = dict(기준일=end.isoformat(), 시작일=start.isoformat(), companies={}, formats={}, tb={}, jnet={}, nlines={}, specials={},
                 ic_party=dict(ic_party), similar=dict(similar), memo_books=[], memo_targets={}, party_close={}, ic_bal=k_rows('채권채무'),
                 ic_pl=ic_pl, div=div, ppe=ppe, timing=tim, acct_cat={}, acct_map={}, nvouchers={})
    for c in codes:
        truth['companies'][c] = dict(이름=names[c][0], 영문=names[c][1], 사업자번호=brns[c], 구분=kinds[c])
    import unicodedata
    nz = lambda s: unicodedata.normalize('NFKC', s).replace(' ', '')  # noqa: E731
    for c, b in books.items():
        truth['formats'][c] = (b.fmt, b.tbfmt)
        truth['tb'][c] = {nz(a): (b.open.get(a, 0), b.close[a]) for a in b.close}
        jn = defaultdict(lambda: [0, 0])
        n = 0
        sp = defaultdict(int)
        for d, lines in b.vouchers:
            for a, dr, cr, p, memo in lines:
                jn[nz(a)][0] += dr
                jn[nz(a)][1] += cr
                n += 1
                if a == '감가상각누계액':
                    sp['감가상각누계액'] += 1
                if a == '이월이익잉여금':
                    sp['이월이익잉여금'] += 1
                if memo == '1월 계정사용료':
                    sp['1월 계정사용료'] += 1
        truth['jnet'][c] = {k: list(v) for k, v in jn.items()}
        truth['nlines'][c] = n
        truth['nvouchers'][c] = len(b.vouchers)
        truth['specials'][c] = dict(sp)
        for a in b.close:
            truth['acct_cat'][a] = CAT.get(a, '')
            truth['acct_map'][nz(a)] = acct_map.get(a, a)
        files = _write_company(b, party_reg[c], out_dir, start, end, names[c][0], {k: v[0] for k, v in names.items()})
        for kind, path in files:
            man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=c, 종류=kind, 파일=path))
        if b.fmt == 'M':
            truth['memo_books'].append(c)
            truth['memo_targets'][c] = sorted({p[1] for _, lines in b.vouchers for *_, p, _ in [x for x in lines] if p and p[0] == 'IC'})
        # 거래처별 잔액 정답
        pc = {}
        bal = defaultdict(int)
        for (a, p), o in b.popen.items():
            bal[(a, p)] += o
        for d, lines in b.vouchers:
            for a, dr, cr, p, memo in lines:
                if p is not None and a in b.party_accts:
                    bal[(a, p)] += dr - cr
        for (a, p), v in bal.items():
            if v:
                sg = 1 if b.kind.get(a) == '자산' else -1
                pc[(nz(a), party_reg[c][p][1])] = sg * v
        truth['party_close'][c] = pc
    # 투자주식 명세(보유회사)와 주주명부(종속기업)
    holders = defaultdict(list)
    own = spec.get('소유관계') or []
    for row in cos:
        if row[2] != '종속':
            continue
        hs = [(o[0], o[2]) for o in own if o[1] == row[0]] or [(codes[0], row[5])]
        for h, s in hs:
            holders[h].append((row[0], s, row[8] if len(row) > 8 else None))
    truth['investments'] = {h: [(t, s, cst) for t, s, cst in v] for h, v in holders.items()}
    for h, items in holders.items():
        p = os.path.join(out_dir, f'{h}_투자주식명세.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '투자주식명세'
        ws.append(['투자주식 명세서'])
        ws.append([f'기준일 : {end.isoformat()}'])
        ws.append([])
        ws.append(['회사명', '보유주식수', '지분율', '취득원가', '기말장부금액'])
        for t, s, cst in items:
            ws.append([names[t][0] if r.random() < 0.5 else f'㈜{names[t][0]}', int(round(float(s) * 100000)), float(s), cst, cst])
        ws.append(['합계', None, None, sum(int(x[2] or 0) for x in items), sum(int(x[2] or 0) for x in items)])
        wb.save(p)
        man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=h, 종류='투자주식', 파일=p))
    for row in cos:
        if row[2] != '종속':
            continue
        t = row[0]
        p = os.path.join(out_dir, f'{t}_주주명부.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '주주명부'
        ws.append(['주주명부'])
        ws.append([])
        ws.append(['주주명', '주식수', '지분율'])
        hs = [(o[0], o[2]) for o in own if o[1] == t] or [(codes[0], row[5])]
        rest = 100000
        for h, s in hs:
            q = int(round(float(s) * 100000))
            ws.append([f'주식회사 {names[h][0]}', q, float(s)])
            rest -= q
        if rest:
            ws.append(['기타주주', rest, rest / 100000])
        ws.append(['합계', 100000, 1.0])
        wb.save(p)
        man['자료'].append(dict(번호=len(man['자료']) + 1, 회사=t, 종류='주주명부', 파일=p))
    mp = os.path.join(out_dir, '스캔대상목록.json')
    with open(mp, 'w', encoding='utf-8') as fh:
        json.dump(man, fh, ensure_ascii=False, indent=1)
    return mp, truth


# ---------------------------------------------------------------- 파일 쓰기
def _party_cols(reg, p):
    if p is None:
        return '', '', ''
    code, nm, bn = reg[p]
    return code, nm, bn


def _write_company(b, reg, out, start, end, cname, shortn):
    files = []
    jp = os.path.join(out, f'{b.code}_{"계정별원장" if b.fmt == "B1" else "분개장"}.xlsx')
    wb = openpyxl.Workbook()
    ws = wb.active
    if b.fmt == 'A1':
        ws.title = '분개장'
        ws.append(['분 개 장'])
        ws.append([f'회사명 : {cname}'])
        ws.append([f'기간 : {start.isoformat()} ~ {end.isoformat()}'])
        head = ['전표일자', '전표번호', '계정코드', '계정과목', '차변', '대변', '거래처코드', '거래처명', '사업자번호', '적요', '부서']
        ws.append(head)
        n = 0
        tdr = tcr = 0
        for vi, (d, lines) in enumerate(b.vouchers, 1):
            for j, (a, dr, cr, p, memo) in enumerate(lines):
                pc, pn, bn = _party_cols(reg, p)
                ws.append([dt.datetime(d.year, d.month, d.day), f'{vi:05d}', _code(a), a, dr or None, cr or None, pc, pn,
                           _fmt_brn(bn) if bn else None, memo, '관리팀'])
                tdr += dr
                tcr += cr
                n += 1
                if vi == 3 and j == 0:
                    ws.append([dt.datetime(d.year, d.month, d.day), f'{vi:05d}', _code(a), a, 0, 0, None, None, None, '단수 조정', None])
            if vi == len(b.vouchers) // 2:
                ws.append(head)
        ws.append([None, None, None, None, f'{tdr:,}', f'{tcr:,}', None, None, None, '합계', None])
        files.append(('분개장', jp))
    elif b.fmt == 'A1D':
        ws.title = '전표'
        ws.append(['전표일자', '번호', '구분', '계정코드', '계정과목', '차변', '대변', '거래처', '거래처코드', '적요'])
        seq = defaultdict(int)
        tdr = tcr = n = 0
        for d, lines in b.vouchers:
            seq[d] += 1
            for a, dr, cr, p, memo in lines:
                pc, pn, bn = _party_cols(reg, p)
                ws.append([d.strftime('%Y%m%d'), f'{seq[d]:05d}', '차변' if dr else '대변', _code(a), a, dr, cr, pn or None, None, memo])
                tdr += dr
                tcr += cr
                n += 1
        ws.append([f'합계 ( 건수 : {n} )', None, None, None, None, f'{tdr:,}', f'{tcr:,}', None, None, None])
        files.append(('분개장', jp))
    elif b.fmt == 'A2':
        ws.title = '凭证'
        ws.append(['일자', '전표번호', '계정과목', '적요', '차변', '대변'])
        for vi, (d, lines) in enumerate(b.vouchers, 1):
            for j, (a, dr, cr, p, memo) in enumerate(lines):
                pc, pn, bn = _party_cols(reg, p)
                acct = f'{a} - {pn}' if (pn and a in b.party_accts) else a
                ws.append([dt.datetime(d.year, d.month, d.day) if j == 0 else None, f'일반-{vi:04d}' if j == 0 else None, acct, memo,
                           dr or None, cr or None])
        ws.append(['합계', None, None, None, None, None])
        files.append(('분개장', jp))
    elif b.fmt == 'M':
        ws.title = '분개장'
        ws.append(['일자', '전표번호', '계정코드', '계정과목', '차변금액', '대변금액', '적요'])
        for vi, (d, lines) in enumerate(b.vouchers, 1):
            for a, dr, cr, p, memo in lines:
                pc, pn, bn = _party_cols(reg, p)
                short = shortn[p[1]] if (p is not None and p[0] == 'IC') else pn
                ws.append([d.isoformat(), f'{d.strftime("%Y%m")}-{vi:04d}', _code(a), a, dr, cr, f'{short} {memo}'.strip()])
        files.append(('분개장', jp))
    elif b.fmt == 'B1':
        ws.title = '계정별원장_1'
        by = OrderedDict()
        for a in sorted(b.close, key=lambda x: _code(x)):
            by[a] = []
        for d, lines in b.vouchers:
            for a, dr, cr, p, memo in lines:
                by.setdefault(a, []).append((d, dr, cr, p, memo))
        tdr = sum(x[1] for v in by.values() for x in v)
        tcr = sum(x[2] for v in by.values() for x in v)
        ws.append([None, None, None, None, None, None, None, tdr, tcr, None])
        ws.append(['계정코드', '계정명', '날짜', '적요', '코드', '거래처명', '사업자번호', '차변', '대변', '잔액'])
        for a, rows in by.items():
            if not rows and not b.open.get(a):
                continue
            normal = 1 if (b.kind.get(a) in ('자산', '비용') and a != '감가상각누계액') else -1
            o = b.open.get(a, 0)
            bal = normal * o
            code = _code(a)
            if o:
                ws.append([code, a, None, '[ 전 기 이 월 ]', None, None, None, o if o > 0 else None, -o if o < 0 else None, bal])
            rows = sorted(rows, key=lambda x: x[0])
            for i, (d, dr, cr, p, memo) in enumerate(rows):
                pc, pn, bn = _party_cols(reg, p)
                bal += normal * (dr - cr)
                last_of_day = i == len(rows) - 1 or rows[i + 1][0] != d
                ws.append([code, a, d.strftime('%Y/%m/%d'), memo, pc or None, pn or None, _fmt_brn(bn) if bn else None, dr or None, cr or None,
                           bal if last_of_day else None])
                if i == len(rows) - 1 or rows[i + 1][0].month != d.month:
                    mdr = sum(x[1] for x in rows if x[0].month == d.month)
                    mcr = sum(x[2] for x in rows if x[0].month == d.month)
                    ws.append([None, None, None, '[ 월 계 ]', None, None, None, mdr, mcr, None])
                    ws.append([None, None, None, '[ 누 계 ]', None, None, None, None, None, None])
        files.append(('계정별원장', jp))
    wb.save(jp)
    # 시산표
    tp = os.path.join(out, f'{b.code}_시산표.xlsx')
    wb = openpyxl.Workbook()
    ws = wb.active
    jn = defaultdict(lambda: [0, 0])
    for d, lines in b.vouchers:
        for a, dr, cr, p, memo in lines:
            jn[a][0] += dr
            jn[a][1] += cr
    order = ['자산', '부채', '자본-기타', '자본-OCI누계', '자본-이익잉여금', '수익', '비용']
    grp = OrderedDict((k, [a for a in b.close if b.kind.get(a) == k]) for k in order)
    if b.tbfmt == 'D1':
        ws.title = '합계잔액시산표'
        ws.append(['합 계 잔 액 시 산 표'])
        ws.append([f'제 1 기 {end.isoformat()} 현재'])
        ws.append(['(단위 : 원)'])
        ws.append(['차변잔액', '차변합계', '계정과목', '대변합계', '대변잔액'])
        T = [0, 0, 0, 0]
        for k, accts in grp.items():
            if not accts:
                continue
            rows = []
            for a in accts:
                o, cl = b.open.get(a, 0), b.close[a]
                sdr = max(o, 0) + jn[a][0]
                scr = max(-o, 0) + jn[a][1]
                nm = ' '.join(a) if len(a) <= 4 and b.idx % 3 == 0 else a
                rows.append([max(cl, 0), sdr, nm, scr, max(-cl, 0)])
            tot = [sum(x[i] for x in rows) for i in (0, 1, 3, 4)]
            ws.append([tot[0], tot[1], f'< {k.split("-")[0]} >', tot[2], tot[3]])
            for x in rows:
                ws.append(x)
            T = [T[i] + tot[i] for i in range(4)]
        ws.append([T[0], T[1], '합 계', T[2], T[3]])
    else:
        ws.title = '계정잔액표'
        ws.append(['계정잔액표'])
        ws.append(['계정코드', '계정명', '기초', None, '당기', None, '기말', None])
        ws.append([None, None, '차변', '대변', '차변', '대변', '차변', '대변'])
        for k, accts in grp.items():
            for a in accts:
                o, cl = b.open.get(a, 0), b.close[a]
                ws.append([_code(a), a, max(o, 0), max(-o, 0), jn[a][0], jn[a][1], max(cl, 0), max(-cl, 0)])
    wb.save(tp)
    files.append(('시산표', tp))
    # 거래처 목록
    mp = os.path.join(out, f'{b.code}_거래처.xlsx')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '거래처등록'
    ws.append(['거래처코드', '거래처명', '사업자등록번호', '업태'])
    for k, (code, nm, bn) in reg.items():
        ws.append([code, nm, _fmt_brn(bn) if bn else None, '도소매' if k[0] == 'EXT' else '제조'])
    wb.save(mp)
    files.append(('거래처마스터', mp))
    # 거래처별 잔액명세(계정마다 시트)
    pp = os.path.join(out, f'{b.code}_거래처잔액.xlsx')
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    pa = [a for a in b.close if a in b.party_accts]
    bal = defaultdict(int)
    for (a, p), o in b.popen.items():
        bal[(a, p)] += o
    for d, lines in b.vouchers:
        for a, dr, cr, p, memo in lines:
            if a in pa and p is not None:
                bal[(a, p)] += dr - cr
    for a in pa:
        ws = wb.create_sheet(a)
        ws.append([f'{a} 거래처별 잔액명세서'])
        ws.append([f'기준일 : {end.isoformat()}'])
        ws.append([])
        ws.append(['거래처', '전기이월', '차변', '대변', '잔액'])
        sg = 1 if b.kind.get(a) == '자산' else -1
        acct_total = sg * b.close[a]
        listed = 0
        for (aa, p), v in bal.items():
            if aa != a or not v:
                continue
            o = b.popen.get((a, p), 0)
            ws.append([reg[p][1], sg * o, None, None, sg * v])
            listed += sg * v
        if acct_total - listed:
            ws.append(['기타', None, None, None, acct_total - listed])
        ws.append(['합계', None, None, None, acct_total])
    if pa:
        wb.save(pp)
        files.append(('거래처잔액', pp))
    return files
