# -*- coding: utf-8 -*-
"""내부거래 스캔(2·3단계): 회사별 연결회사 거래처 기준 집계와 양사 쌍 대사.

신호
  L12 내부 채권채무   L10 내부 매출·매입   L11 용역·기타 수익비용   L19 이자   L20 배당
  L13 기말 시점차이(미착품, 송금 중, 기간 귀속)   L60 내부 현금흐름(현금 계정 상대 전표)

재료: 표준 전표 줄(J), 표준 잔액 줄(B), 거래처 사전(PartyDict), 계정 범주(AccountMap).
거래처 판정
  확정 거래처 줄만 초안 금액에 넣는다. 거래처 칸이 없는 장부(적요 장부)에서 적요로 찾은 후보는 넣되 비고에 적는다.
  거래처 칸이 있는 장부의 후보(비슷한 명칭)는 초안에 넣지 않고 '거래처 후보' 목록으로만 보여 준다(거래처 사전에서 확정하면 들어간다).
  거래처가 빈 줄은 같은 전표의 거래처 줄이 연결회사 한 곳만 가리킬 때 그 회사로 본다(전표 상대).
금액은 모두 정수 원, 정상잔액 방향 양수. 판단 문장을 만들지 않고 유형 분류만 규칙으로 한다.

collect(J, pdict, amap)                -> ICSet(lines, cands)
bs_items(ics, B, pdict, amap)          -> [item]   채권채무(기초 = 거래처 잔액명세 전기이월, 기말 = 기초 + 장부 증감, 명세 기말 비교)
pl_items(ics)                          -> [item]   수익·비용(자산 계상 매입 포함)
pair_items(items, kind, tol, ...)      -> [pair]   회사쌍 + 계정 범주 쌍 매칭, 차이 유형
timing(ics, end, window, tol)          -> (짝 목록, 시점차이 후보)
dividends(J, ics, amap, pdict)         -> [row]
cash_flows(ics, bs, cf_items)          -> (현금 전표 집계, CF내부거래 행)
"""
import datetime as dt
import re
from collections import OrderedDict, defaultdict

from .accounts import CATEGORIES, PAIRS
from .common import norm_account

CLOSING_RE = re.compile(r'손익대체|집합손익|결산대체|손익계정대체|本年利润|损益结转|期末结转')
DIV_RE = re.compile(r'배당|股利|dividend', re.I)

BS_CATS = tuple(c for c, v in CATEGORIES.items() if v[2] == '채권채무' and v[0] in ('자산', '부채') and c != '대손충당금') + ('미지급배당금',)
REV_CATS = ('매출', '용역수익', '임대료수익', '이자수익', '기타수익')
EXP_CATS = ('매출원가', '매입', '용역비', '임차료', '이자비용', '판매관리비', '기타비용')
CAP_CATS = ('재고자산', '유형자산', '무형자산', '사용권자산')       # 비용 대신 자산으로 계상한 매입(계정 분류 차이 판정용)
BS_PAIRS = {k: tuple(v) for k, v in PAIRS.items()}
BS_PAIRS['미지급배당금'] = ('미수금', '미수수익')
BS_PAIRS['미수금'] = tuple(BS_PAIRS.get('미수금', ())) + ('미지급배당금',)
PL_PAIRS = {k: tuple(v) + (CAP_CATS if k == '매출' else ()) for k, v in PAIRS.items()}
WC = {'매출채권': '매출채권의 감소(증가)', '미수금': '미수금의 감소(증가)', '선급금': '선급금의 감소(증가)', '미수수익': '미수수익의 감소(증가)',
      '선급비용': '선급비용의 감소(증가)', '매입채무': '매입채무의 증가(감소)', '미지급금': '미지급금의 증가(감소)',
      '미지급비용': '미지급비용의 증가(감소)', '선수금': '선수금의 증가(감소)', '선수수익': '선수수익의 증가(감소)'}
# 현금 상대 범주 -> (활동, 유입 항목, 유출 항목, 항목 낱말, 유입 낱말, 유출 낱말)
CF_RULE = {
    '대여금': ('투자', '대여금의 감소', '대여금의 증가', ('대여금',), ('감소', '회수'), ('증가', '대여')),
    '사채투자': ('투자', '투자채권의 처분', '투자채권의 취득', ('채권', '사채'), ('처분', '감소', '상환'), ('취득', '증가')),
    '투자주식': ('투자', '종속기업주식의 처분', '종속기업주식의 취득', ('종속기업', '투자주식', '출자'), ('처분', '감소'), ('취득', '증가', '출자')),
    '유형자산': ('투자', '유형자산의 처분', '유형자산의 취득', ('유형자산',), ('처분', '감소'), ('취득', '증가')),
    '무형자산': ('투자', '무형자산의 처분', '무형자산의 취득', ('무형자산',), ('처분', '감소'), ('취득', '증가')),
    '보증금자산': ('투자', '보증금의 감소', '보증금의 증가', ('보증금',), ('감소', '회수'), ('증가', '지급')),
    '차입금': ('재무', '차입금의 증가', '차입금의 상환', ('차입금',), ('증가', '차입'), ('상환', '감소')),
    '사채': ('재무', '사채의 발행', '사채의 상환', ('사채',), ('발행', '증가'), ('상환', '감소')),
    '보증금부채': ('재무', '보증금의 증가', '보증금의 감소', ('보증금',), ('증가', '수령'), ('감소', '반환')),
    '리스부채': ('재무', '리스부채의 증가', '리스부채의 상환', ('리스',), ('증가',), ('상환', '감소', '지급')),
    '자본금': ('재무', '유상증자', '유상감자', ('증자', '감자', '자본'), ('증자',), ('감자',)),
    '이자수익': ('영업', '이자의 수취', '이자의 수취', ('이자',), ('수취', '수입'), ('수취',)),
    '이자비용': ('영업', '이자의 지급', '이자의 지급', ('이자',), ('지급',), ('지급',)),
}
for _c in ('유형자산처분이익', '유형자산처분손실', '감가상각누계액'):
    CF_RULE[_c] = CF_RULE['유형자산']
CF_RULE['자본잉여금'] = CF_RULE['자본금']
CF_RULE['미수수익'] = CF_RULE['이자수익']
CF_RULE['미지급비용'] = CF_RULE['이자비용']
DIV_AUTO = ('배당금수익', '배당 지급', '이익잉여금', '미지급배당금')


def signal_of(cat):
    if cat in ('이자수익', '이자비용', '미수수익', '미지급비용'):
        return 'L19'
    if cat in ('매출', '매입', '매출원가') + CAP_CATS:
        return 'L10'
    if cat in BS_CATS:
        return 'L12'
    return 'L11'


def side(cat):
    return CATEGORIES.get(cat, ('', 'D', ''))[1]


def normal(ln, cat):
    """정상잔액 방향 금액(차변 범주 = 차변 - 대변)."""
    return (ln.debit - ln.credit) if side(cat) == 'D' else (ln.credit - ln.debit)


def _is_foreign(ln):
    c = str(ln.currency or '').strip().upper()
    return bool(c and c not in ('KRW', 'WON', '원', '₩')) or (ln.fc_amount not in (None, '', 0) and c not in ('KRW',))


class ICLine:
    __slots__ = ('ln', 'co', 'tgt', 'st', 'via', 'cat')

    def __init__(self, ln, co, tgt, st, via, cat):
        self.ln, self.co, self.tgt, self.st, self.via, self.cat = ln, co, tgt, st, via, cat

    @property
    def memo_cand(self):
        return self.via == '적요'


class ICSet:
    def __init__(self):
        self.lines = defaultdict(list)     # 회사 -> [ICLine] 초안에 쓰는 줄(확정, 전표 상대, 적요 후보)
        self.cands = []                    # 초안에 넣지 않은 후보 거래처 줄
        self.cash = defaultdict(list)      # 회사 -> [ICLine] 현금 범주 줄(거래처 없음 포함, 현금흐름용)
        self.tagged = {}                   # 회사 -> [(ln, cat, tgt, st, via)]


# ---------------------------------------------------------------- 1. 줄 모으기
def collect(J, pdict, amap):
    ic = set(pdict.ic_codes())
    S = ICSet()
    S.ic_codes = ic
    for co, lines in J.items():
        tags = []
        cats = []
        decl = set()        # 배당 선언 묶음(이익잉여금·배당 차변 + 적요 배당): 지급회사 쪽이라 수취 배당으로 보지 않는다
        for ln in lines:
            if 'opening' in ln.flags or ('closing' in ln.flags and (CLOSING_RE.search(ln.memo or '') or CLOSING_RE.search(ln.memo2 or ''))):
                continue
            cat, _ = amap.category(co, ln.acct_code, ln.acct_name)
            cats.append((ln, cat))
            if cat in ('이익잉여금', '배당 지급') and ln.debit > ln.credit and (cat == '배당 지급' or DIV_RE.search(f'{ln.memo} {ln.memo2}')):
                decl.add(ln.voucher_key or ('d', ln.date))
        for ln, cat in cats:
            if cat not in ('배당금수익', '현금') + BS_CATS + CAP_CATS and ln.credit > ln.debit and \
                    (ln.voucher_key or ('d', ln.date)) not in decl and \
                    (DIV_RE.search(ln.acct_name or '') or DIV_RE.search(f'{ln.memo} {ln.memo2}')):
                cat = '배당금수익'          # 수익 계정에 적요 '배당'으로 받은 배당(수입배당금, 기타수익 등)
            has_party = bool(ln.party_code or ln.party_name)
            t, st = pdict.resolve_line(ln)
            via = '거래처' if has_party else ('적요' if t else '')
            tags.append([ln, cat, t, st, via])
        byv = defaultdict(list)
        for x in tags:
            if x[0].voucher_key:
                byv[x[0].voucher_key].append(x)
        for xs in byv.values():
            withp = [x for x in xs if x[4]]
            if not withp or len(withp) == len(xs):
                continue
            tg = {(x[2] if (x[3] == '확정' and x[2] in ic and x[2] != co) else ('?' if x[3] == '후보' else None)) for x in withp}
            if len(tg) == 1:
                T = next(iter(tg))
                if T not in (None, '?'):
                    for x in xs:
                        if not x[4]:
                            x[2], x[3], x[4] = T, '확정', '전표'
        S.tagged[co] = tags
        for ln, cat, t, st, via in tags:
            if t and t != co and t in ic and (st == '확정' or (st == '후보' and via == '적요')):
                il = ICLine(ln, co, t, st, via, cat)
                S.lines[co].append(il)
                if cat == '현금':
                    S.cash[co].append(il)
            elif t and t != co and t in ic and st == '후보':
                S.cands.append(ICLine(ln, co, t, st, via, cat))
    return S


def _refs(lst, ln, n=8):
    r = ln.ref()
    if r not in lst and len(lst) < n:
        lst.append(r)


# ---------------------------------------------------------------- 2. 채권채무 집계(L12)
def _sched_mode(bals, acct_norm, sched_sum):
    tb = [b for b in bals if b.src_kind == 'tb' and b.is_leaf and b.acct_norm == acct_norm]
    if not tb:
        return None
    t = sum(b.close_signed or 0 for b in tb)
    if t == sched_sum:
        return 'signed'
    if t == -sched_sum:
        return 'neg'
    return None


def bs_items(S, B, pdict, amap):
    ic = set(pdict.ic_codes())
    items = OrderedDict()

    def get(co, tgt, cat, acct_name, acct_norm, code=''):
        k = (co, tgt, cat, acct_norm)
        it = items.get(k)
        if it is None:
            it = items[k] = dict(co=co, tgt=tgt, cat=cat, acct=acct_name, norm=acct_norm, code=code or '', move=0, open=None, sched=None,
                                 refs=[], cand=False, fc=defaultdict(lambda: 0), foreign=False, nlines=0, lines=[])
        if code and not it['code']:
            it['code'] = code
        return it
    for co, xs in S.lines.items():
        for x in xs:
            if x.cat not in BS_CATS:
                continue
            ln = x.ln
            it = get(co, x.tgt, x.cat, ln.acct_name, ln.acct_norm, ln.acct_code)
            it['move'] += normal(ln, x.cat)
            it['nlines'] += 1
            it['cand'] = it['cand'] or x.memo_cand
            it['lines'].append(ln)
            _refs(it['refs'], ln)
            if _is_foreign(ln):
                it['foreign'] = True
                if ln.fc_amount not in (None, ''):
                    s = 1 if (ln.debit - ln.credit) >= 0 else -1
                    it['fc'][str(ln.currency or '').upper()] += s * abs(ln.fc_amount) * (1 if side(x.cat) == 'D' else -1)
    covered = defaultdict(set)
    tb_zero = defaultdict(set)      # 시산표 기말이 0 인 계정: 모든 거래처 기말 0
    for co, bals in B.items():
        tbs = defaultdict(lambda: None)
        for b in bals:
            if b.src_kind == 'tb' and b.is_leaf:
                tbs[b.acct_norm] = (tbs[b.acct_norm] or 0) + (b.close_signed or 0)
        tb_zero[co] = {k for k, v in tbs.items() if v == 0}
        pb = [b for b in bals if b.src_kind == 'party_balance']
        if not pb:
            continue
        covered[co] |= {b.acct_norm for b in pb}
        sums = defaultdict(int)
        for b in pb:
            sums[b.acct_norm] += b.close_signed or 0
        modes = {k: _sched_mode(bals, k, v) for k, v in sums.items()}
        for b in pb:
            t, st = pdict.resolve(co, b.party_code, b.party_name, b.party_brn)
            if st != '확정' or not t or t == co or t not in ic:
                continue
            cat, _ = amap.category(co, b.acct_code, b.acct_name)
            if cat not in BS_CATS:
                continue
            md = modes.get(b.acct_norm)
            sd = side(cat)

            def nm(v):
                if v in (None, ''):
                    return None
                signed = v if md == 'signed' else (-v if md == 'neg' else (v if sd == 'D' else -v))
                return signed if sd == 'D' else -signed
            it = get(co, t, cat, b.acct_name, b.acct_norm, b.acct_code)
            it['sched'] = (it['sched'] or 0) + (nm(b.close_signed) or 0)
            o = nm(b.open_signed)
            if o is not None:
                it['open'] = (it['open'] or 0) + o
            elif it['open'] is None:
                it['open'] = None
            it.setdefault('sched_rows', []).append(f'{b.src_id}:{b.src_sheet}:{b.src_row}')
    out = []
    for it in items.values():
        # 기초: 명세 전기이월 > 명세 기말 - 당기 증감(명세에 없는 거래처는 기말 0) > 모름(당기 증감만)
        if it['open'] is not None:
            it['open_how'] = '명세 전기이월'
        elif it['sched'] is not None or it['norm'] in covered.get(it['co'], ()):
            if it['sched'] is None:
                it['sched'] = 0
            it['open'] = it['sched'] - it['move']
            it['open_how'] = '명세 기말 역산'
        elif it['norm'] in tb_zero.get(it['co'], ()):
            it['open'] = -it['move']
            it['open_how'] = '시산표 기말 0'
        else:
            it['open'] = 0
            it['open_how'] = '모름'
        it['open_known'] = it['open_how'] != '모름'
        it['amt'] = it['open'] + it['move']
        it['fc'] = dict(it['fc'])
        out.append(it)
    return out


# ---------------------------------------------------------------- 3. 수익비용 집계(L10·L11·L19)
def pl_items(S):
    items = OrderedDict()
    for co, xs in S.lines.items():
        for x in xs:
            if x.cat not in REV_CATS + EXP_CATS + CAP_CATS:
                continue
            ln = x.ln
            if x.cat in CAP_CATS and ln.debit <= 0:
                continue
            k = (co, x.tgt, x.cat, ln.acct_norm)
            it = items.get(k)
            if it is None:
                it = items[k] = dict(co=co, tgt=x.tgt, cat=x.cat, acct=ln.acct_name, norm=ln.acct_norm, code=ln.acct_code or '', amt=0, refs=[],
                                     cand=False, fc={}, foreign=False, nlines=0, lines=[], cap=x.cat in CAP_CATS, prop=False)
            it['amt'] += (ln.debit - ln.credit) if x.cat in CAP_CATS else normal(ln, x.cat)
            it['nlines'] += 1
            it['cand'] = it['cand'] or x.memo_cand
            it['prop'] = it['prop'] or x.via == '전표'
            it['lines'].append(ln)
            it['foreign'] = it['foreign'] or _is_foreign(ln)
            if ln.fc_amount not in (None, ''):
                cur = str(ln.currency or '').upper()
                it['fc'][cur] = it['fc'].get(cur, 0) + abs(ln.fc_amount) * (1 if normal(ln, x.cat) >= 0 else -1)
            _refs(it['refs'], ln)
    return list(items.values())


# ---------------------------------------------------------------- 4. 양사 쌍 대사
def pair_items(items, kind, tol=1, fx_tol=0.03, tim=None):
    """kind 'bs' | 'pl'. A 쪽 = 채권(차변 범주) 또는 수익, B 쪽 = 채무 또는 비용(자산 계상 포함).
    반환 [dict(a, b, 쌍, 차이, 유형, 신호)]. a·b 는 item 또는 None."""
    if kind == 'bs':
        A = [i for i in items if side(i['cat']) == 'D' and i['amt']]
        Bs = [i for i in items if side(i['cat']) == 'C' and i['amt']]
        P = BS_PAIRS
    else:
        A = [i for i in items if i['cat'] in REV_CATS and i['amt']]
        Bs = [i for i in items if i['cat'] in EXP_CATS and i['amt']]
        P = PL_PAIRS
    caps = defaultdict(list)       # 매입회사 자산 계상(재고·유형자산 등): 짝 없는 수익과만 맞춰 본다
    if kind != 'bs':
        for i in items:
            if i['cat'] in CAP_CATS and i['amt'] > 0:
                caps[(i['tgt'], i['co'])].append(i)
    groups = defaultdict(lambda: ([], []))
    for a in A:
        groups[(a['co'], a['tgt'])][0].append(a)
    for b in Bs:
        groups[(b['tgt'], b['co'])][1].append(b)
    tim_by = defaultdict(list)
    for t in tim or []:
        tim_by[frozenset((t['회사'], t['상대']))].append(t)
    out = []
    for (ca, cb), (xa, xb) in sorted(groups.items()):
        cand = []
        for i, a in enumerate(xa):
            for j, b in enumerate(xb):
                ok = b['cat'] in P.get(a['cat'], ())
                d = abs(a['amt'] - b['amt'])
                if not ok and d > tol:
                    continue
                if b.get('cap') and d > tol:
                    continue
                cand.append(((0 if d <= tol else 1), (0 if ok else 1), d, i, j, ok))
        cand.sort()
        ua, ub, rows = set(), set(), []
        for _, _, d, i, j, ok in cand:
            if i in ua or j in ub:
                continue
            ua.add(i)
            ub.add(j)
            rows.append(dict(a=xa[i], b=xb[j], ok=ok))
        cl = list(caps.get((ca, cb), []))
        for i, a in enumerate(xa):
            if i not in ua:
                c = next((c for c in cl if abs(c['amt'] - a['amt']) <= tol), None)
                if c is not None:
                    cl.remove(c)
                rows.append(dict(a=a, b=c, ok=c is None))
        for j, b in enumerate(xb):
            if j not in ub:
                rows.append(dict(a=None, b=b, ok=True))
        ts = tim_by.get(frozenset((ca, cb)), [])
        tamts = [t['금액'] for t in ts]
        singles = [r for r in rows if r['a'] is None or r['b'] is None]
        for r in rows:
            a, b = r['a'], r['b']
            av, bv = (a['amt'] if a else 0), (b['amt'] if b else 0)
            d = av - bv
            r.update(쌍=(ca, cb), 차이=d, 신호=signal_of((a or b)['cat']))
            if a and b and b.get('cap'):
                r['유형'] = '계정 분류 차이'
            elif a and b and abs(d) <= tol:
                r['유형'] = '일치' if r['ok'] else '계정 분류 차이'
            elif tamts and (abs(d) in tamts or abs(abs(d) - sum(tamts)) <= tol):
                r['유형'] = '시점차이'
            elif a and b and _fx_diff(a, b, d, fx_tol):
                r['유형'] = '환율 차이'
            elif a and b:
                other = [s for s in singles if abs(((s['a'] or s['b'])['amt']) - abs(d)) <= tol]
                r['유형'] = '계정 분류 차이' if other else '금액 차이'
                if other:
                    other[0]['split'] = True
            else:
                r['유형'] = '한쪽만 있음'
        for r in rows:
            if r.pop('split', False) and r['유형'] == '한쪽만 있음':
                r['유형'] = '계정 분류 차이'
        out += rows
    return out


def _fx_diff(a, b, d, fx_tol):
    if not (a.get('foreign') or b.get('foreign')):
        return False
    fa, fb = a.get('fc') or {}, b.get('fc') or {}
    for cur in set(fa) & set(fb):
        if cur and abs(abs(fa[cur]) - abs(fb[cur])) < 0.005:
            return True
    base = max(abs(a['amt']), abs(b['amt'])) or 1
    return abs(d) <= fx_tol * base


# ---------------------------------------------------------------- 5. 시점차이(L13)
def _events(S):
    ev = OrderedDict()
    for co, xs in S.lines.items():
        for x in xs:
            ln = x.ln
            key = (co, ln.voucher_key, x.tgt) if ln.voucher_key else (co, ln.date, x.tgt, 'd')
            e = ev.get(key)
            if e is None:
                e = ev[key] = dict(회사=co, 상대=x.tgt, 일자=ln.date, 전표=ln.voucher_key or '', dr=0, cr=0, cats=set(), refs=[], cash=0, key=key)
            e['dr'] += ln.debit
            e['cr'] += ln.credit
            e['cats'].add(x.cat)
            if x.cat == '현금':
                e['cash'] += ln.debit - ln.credit
            _refs(e['refs'], ln, 4)
    out = []
    for e in ev.values():
        e['금액'] = max(e['dr'], e['cr'])
        if not e['금액'] or e['일자'] is None:
            continue
        c = e['cats']
        if e['cash']:
            e['성격'] = '현금 수취' if e['cash'] > 0 else '현금 지급'
        elif c & set(REV_CATS) or ('매출채권' in c and e['dr'] >= e['cr'] and not c & set(EXP_CATS)):
            e['성격'] = '판매'
        elif c & (set(EXP_CATS) | set(CAP_CATS)) or '매입채무' in c:
            e['성격'] = '매입'
        else:
            e['성격'] = '기타'
        out.append(e)
    return out


def _index(evs):
    """(회사, 상대) -> (금액 정렬 목록, 묶음 목록). 금액 근접 후보를 이분 탐색으로 찾는다(수십만 줄 대비)."""
    tmp = defaultdict(list)
    for n, e in enumerate(evs):
        tmp[(e['회사'], e['상대'])].append((e['금액'], n, e))
    out = {}
    for k, v in tmp.items():
        v.sort(key=lambda x: (x[0], x[1]))
        out[k] = ([x[0] for x in v], [x[2] for x in v])
    return out


def _near(idx, key, amt, tol):
    import bisect
    if key not in idx:
        return []
    amts, evs = idx[key]
    lo = bisect.bisect_left(amts, amt - tol)
    hi = bisect.bisect_right(amts, amt + tol)
    return evs[lo:hi]


COMP = {'판매': ('매입',), '매입': ('판매',), '현금 수취': ('현금 지급',), '현금 지급': ('현금 수취',), '기타': ('기타', '판매', '매입')}


def timing(S, end, window=10, tol=1):
    """기말 전 window 일 안의 내부거래 묶음(전표)을 상대 장부와 금액·날짜로 짝짓는다.
    1차: 금액 차이 tol 이내, 날짜 ±window, 성격이 맞는 것. 2차: 같은 금액이 기간 안 어디든 있으면 짝(날짜 차이 큼).
    반환 (짝 목록, 시점차이 후보 목록)."""
    books = set(S.tagged)
    ev = _events(S)
    idx = _index(ev)
    lo = end - dt.timedelta(days=window)
    focus = [e for e in ev if lo <= e['일자'] <= end and e['상대'] in books]
    focus.sort(key=lambda e: (e['일자'], e['회사'], e['전표']))
    used = set()
    pairs, cands = [], []
    for stage in (1, 2):
        for e in focus:
            if id(e) in used:
                continue
            best = None
            for f in _near(idx, (e['상대'], e['회사']), e['금액'], tol):
                if id(f) in used:
                    continue
                dd = abs((f['일자'] - e['일자']).days)
                comp = f['성격'] in COMP.get(e['성격'], ())
                if stage == 1 and (dd > window or not comp):
                    continue
                if stage == 2 and (not comp or abs(f['금액'] - e['금액']) != 0):
                    continue
                sc = (dd, f['일자'])
                if best is None or sc < best[0]:
                    best = (sc, f)
            if best:
                f = best[1]
                used.add(id(e))
                used.add(id(f))
                pairs.append(dict(회사=e['회사'], 상대=e['상대'], 일자=e['일자'], 전표=e['전표'], 금액=e['금액'], 성격=e['성격'],
                                  짝일자=f['일자'], 짝전표=f['전표'], 짝금액=f['금액'], 판정='짝지음' if stage == 1 else '짝지음(날짜 차이 큼)'))
    for e in focus:
        if id(e) in used:
            continue
        typ = {'판매': '미착품', '매입': '기간 귀속', '현금 지급': '송금 중', '현금 수취': '송금 중'}.get(e['성격'], '기간 귀속')
        key = f"{e['회사']}|{e['전표'] or e['일자'].isoformat()}|{e['상대']}|{e['금액']}"
        cands.append(dict(키=key, 회사=e['회사'], 상대=e['상대'], 일자=e['일자'], 전표=e['전표'], 금액=e['금액'], 성격=e['성격'], 유형=typ,
                          근거=e['refs']))
    return pairs, cands


# ---------------------------------------------------------------- 6. 배당(L20)
def dividends(S, amap):
    """지급회사: 이익잉여금·배당 범주 차변 + 적요 배당 묶음(전표, 전표번호가 없으면 일자)이 선언. 수취 = 같은 묶음의 현금·미지급배당금
    대변 중 연결회사 거래처. 수취회사: 배당금수익 대변(연결회사 거래처). 반환 행 목록."""
    decl = OrderedDict()
    for co, tags in S.tagged.items():
        grp = defaultdict(list)
        for x in tags:
            ln = x[0]
            grp[ln.voucher_key or ('d', ln.date)].append(x)
        for gk, xs in grp.items():
            tot = sum(x[0].debit - x[0].credit for x in xs if x[1] in ('이익잉여금', '배당 지급') and
                      (x[1] == '배당 지급' or DIV_RE.search(f'{x[0].memo} {x[0].memo2}')))
            if tot <= 0:
                continue
            got = defaultdict(int)
            refs = []
            wh = sum(x[0].credit - x[0].debit for x in xs if x[1] == '예수금')
            for ln, cat, t, st, via in xs:
                _refs(refs, ln, 6)
                if ln.credit > ln.debit and cat not in REV_CATS + EXP_CATS + ('예수금', '배당금수익') and t and t != co and \
                        (st == '확정' or (st == '후보' and via == '적요')) and t in S.ic_codes:
                    got[t] += ln.credit - ln.debit
            d = min(x[0].date for x in xs if x[0].date) if any(x[0].date for x in xs) else None
            decl[(co, gk)] = dict(지급회사=co, 총액=tot, 수취=dict(got), 일자=d, 근거=refs, 원천세=wh)
    inc = defaultdict(lambda: dict(금액=0, 계정='', 근거=[], 후보=False))
    for co, xs in S.lines.items():
        for x in xs:
            if x.cat != '배당금수익':
                continue
            e = inc[(x.tgt, co)]
            e['금액'] += normal(x.ln, x.cat)
            e['계정'] = e['계정'] or x.ln.acct_name
            e['후보'] = e['후보'] or x.memo_cand
            _refs(e['근거'], x.ln, 6)
    rows = []
    seen = set()
    by_payer = defaultdict(list)
    for d in decl.values():
        by_payer[d['지급회사']].append(d)
    for payer, ds in by_payer.items():
        recvs = {t for d in ds for t in d['수취']} | {r for (p, r) in inc if p == payer}
        if not recvs:
            for d in ds:
                rows.append(dict(지급회사=payer, 수취회사='외부', 총액=d['총액'], 지급측=0, 수취측=None, 계정='', 일자=d['일자'], 근거=d['근거'],
                                 유형='외부 지급', 후보=False))
            continue
        for r in sorted(recvs):
            e = inc.get((payer, r))
            ev = [d for d in ds if r in d['수취']] or ds
            paid = sum(d['수취'].get(r, 0) for d in ev)
            tot = sum(d['총액'] for d in ev)
            got = e['금액'] if e else paid
            wh = sum(d['원천세'] for d in ev)
            if e and paid and e['금액'] != paid:
                typ = '원천세 차이' if wh and abs(e['금액'] - paid) <= wh else '금액 차이'
            elif e and not paid:
                typ = '수취회사 장부만 있음'
            elif paid and not e:
                typ = '지급회사 장부만 있음'
            else:
                typ = '일치'
            rows.append(dict(지급회사=payer, 수취회사=r, 총액=tot, 지급측=paid, 수취측=e['금액'] if e else None, 계정=(e or {}).get('계정') or '배당금수익',
                             금액=got, 일자=min((d['일자'] for d in ev if d['일자']), default=None), 근거=[x for d in ev for x in d['근거']][:8] +
                             ((e or {}).get('근거') or [])[:4], 유형=typ, 후보=bool(e and e['후보'])))
            seen.add((payer, r))
    for (payer, r), e in inc.items():
        if (payer, r) in seen or payer in by_payer:
            continue
        rows.append(dict(지급회사=payer, 수취회사=r, 총액=None, 지급측=None, 수취측=e['금액'], 계정=e['계정'] or '배당금수익', 금액=e['금액'], 일자=None,
                         근거=e['근거'], 유형='수취회사 장부만 있음', 후보=e['후보']))
    return rows


# ---------------------------------------------------------------- 7. 내부 현금흐름(L60)
def _cash_events(S):
    """연결회사와 주고받은 현금. 현금 줄에 거래처가 있으면 그 줄, 없으면 같은 전표의 연결회사 거래처 줄(현금 반대 부호).
    상대 범주 = 같은 전표에서 금액이 가장 큰 현금 밖 줄의 범주(전표번호가 없는 원장은 같은 날·같은 거래처 줄)."""
    out = []
    for co, tags in S.tagged.items():
        ic_lines = S.lines.get(co, [])
        noncash_by_day = defaultdict(list)
        for x in ic_lines:
            if x.cat != '현금':
                noncash_by_day[(x.ln.date, x.tgt)].append(x)
        grp = defaultdict(list)
        for x in tags:
            if x[0].voucher_key:
                grp[x[0].voucher_key].append(x)
        icv = defaultdict(list)
        for x in ic_lines:
            icv[x.ln.voucher_key or None].append(x)
        done = set()
        for x in S.cash.get(co, []):
            ln = x.ln
            flow = ln.debit - ln.credit
            if ln.voucher_key:
                others = [y for y in grp[ln.voucher_key] if y[1] != '현금']
                pick = [y for y in others if y[2] == x.tgt] or [y for y in others if not y[4]] or others
                cat = max(pick, key=lambda y: abs(y[0].debit - y[0].credit))[1] if pick else ''
            else:
                cand = noncash_by_day.get((ln.date, x.tgt), [])
                ex = [y for y in cand if (y.ln.debit + y.ln.credit) == abs(flow)]
                pick = ex or cand
                cat = max(pick, key=lambda y: abs(y.ln.debit - y.ln.credit)).cat if pick else ''
            out.append(dict(회사=co, 상대=x.tgt, 일자=ln.date, 전표=ln.voucher_key or '', 금액=flow, 범주=cat, 근거=[ln.ref()], 후보=x.memo_cand))
            if ln.voucher_key:
                done.add(ln.voucher_key)
        for vk, xs in grp.items():
            if vk in done:
                continue
            cash = [y for y in xs if y[1] == '현금']
            if not cash:
                continue
            for y in icv.get(vk, []):
                if y.cat == '현금':
                    continue
                flow = -(y.ln.debit - y.ln.credit)
                if flow:
                    out.append(dict(회사=co, 상대=y.tgt, 일자=y.ln.date, 전표=vk, 금액=flow, 범주=y.cat, 근거=[y.ln.ref()], 후보=y.memo_cand))
    return out


def _kind(cat):
    if cat in DIV_AUTO:
        return '배당'
    if cat in CF_RULE:
        return 'cf'
    if cat in WC or cat in REV_CATS + EXP_CATS:
        return '운전자본'
    return '기타'


def cf_item(cf_items, co, act, kws, words, default):
    """입력 폴더 01 CF 시트 항목 중 같은 활동·낱말을 가진 항목. 없으면 기본 이름."""
    its = [it for (a, it) in cf_items.get(co, []) if a == act and any(k in it for k in kws)]
    its = list(OrderedDict.fromkeys(its))
    if default in its:
        return default, '회사 CF 항목'
    if len(its) == 1:
        return its[0], '회사 CF 항목'
    w = [it for it in its if any(x in it for x in words)]
    if w:
        return w[0], '회사 CF 항목'
    if its:
        return its[0], '회사 CF 항목'
    return default, '기본 이름'


def cash_flows(S, bs, cf_items=None, window=5, tol=1):
    cf_items = cf_items or {}
    ev = _cash_events(S)
    for e in ev:
        e['구분'] = _kind(e['범주'])
    # 양사 현금 짝짓기(±window 일, 다음 금액 일치)
    idx = _index(ev)
    used = set()
    for stage in (1, 2):
        for e in sorted(ev, key=lambda e: (e['일자'] or dt.date.min, e['회사'])):
            if id(e) in used:
                continue
            best = None
            for f in _near(idx, (e['상대'], e['회사']), -e['금액'], tol):
                if id(f) in used or not e['일자'] or not f['일자']:
                    continue
                dd = abs((f['일자'] - e['일자']).days)
                if stage == 1 and dd > window:
                    continue
                if best is None or dd < best[0]:
                    best = (dd, f)
            if best:
                f = best[1]
                used.add(id(e))
                used.add(id(f))
                for a, b in ((e, f), (f, e)):
                    a['짝'] = f"{b['회사']} {b['일자'].isoformat()} {b['전표']}".strip()
                    a['판정'] = '짝지음' if stage == 1 else '짝지음(날짜 차이 큼)'
    for e in ev:
        e.setdefault('짝', '')
        if e['상대'] not in S.tagged:
            e.setdefault('판정', '상대 장부 없음')
        else:
            e.setdefault('판정', '상대 장부에서 찾지 못함')
    # 초안 행
    rows = OrderedDict()
    for e in ev:
        if e['구분'] != 'cf':
            continue
        act, nin, nout, kws, win, wout = CF_RULE[e['범주']]
        inflow = e['금액'] > 0
        name, how = cf_item(cf_items, e['회사'], act, kws, win if inflow else wout, nin if inflow else nout)
        k = (e['회사'], e['상대'], act, name)
        r = rows.get(k)
        if r is None:
            r = rows[k] = dict(회사=e['회사'], 상대=e['상대'], 활동=act, 항목=name, 항목근거=how, 금액=0, 근거=[], 출처='현금 전표', 후보=False,
                               범주=e['범주'], 판정=set())
        r['금액'] += e['금액']
        r['후보'] = r['후보'] or e['후보']
        r['판정'].add(e['판정'])
        for x in e['근거']:
            if x not in r['근거'] and len(r['근거']) < 8:
                r['근거'].append(x)
    for it in bs:
        if it['cat'] not in WC or not it['move']:
            continue
        v = -it['move'] if side(it['cat']) == 'D' else it['move']
        name, how = cf_item(cf_items, it['co'], '영업', (it['cat'],), ('감소', '증가'), WC[it['cat']])
        k = (it['co'], it['tgt'], '영업', name)
        r = rows.get(k)
        if r is None:
            r = rows[k] = dict(회사=it['co'], 상대=it['tgt'], 활동='영업', 항목=name, 항목근거=how, 금액=0, 근거=[], 출처='내부 잔액 증감',
                               후보=False, 범주=it['cat'], 판정=set())
        r['금액'] += v
        r['후보'] = r['후보'] or it['cand']
        for x in it['refs']:
            if x not in r['근거'] and len(r['근거']) < 8:
                r['근거'].append(x)
    out = [r for r in rows.values() if r['금액']]
    for r in out:
        r['판정'] = ', '.join(sorted(r['판정']))
    return ev, out


def input_info(folder):
    """입력 폴더에서 기준일 목록, 허용오차, 회사별 잔액 계정, CF 항목, 기존 내부거래 행. 폴더가 없으면 빈 값."""
    import consol_io
    raw = consol_io.read_folder(folder)
    st = raw.get('settings') or {}
    dates = []
    for i in range(1, 7):
        v = st.get(f'기준일{i}')
        if v in (None, ''):
            continue
        d = v.date() if isinstance(v, dt.datetime) else (v if isinstance(v, dt.date) else dt.date.fromisoformat(str(v)[:10]))
        dates.append(d)
    accts = defaultdict(list)
    for r in raw.get('잔액') or []:
        if r[0] and r[1]:
            accts[str(r[0]).strip()].append(str(r[1]).strip())
    cf = defaultdict(list)
    for r in raw.get('CF') or []:
        if r[0] and r[2] and r[4]:
            cf[str(r[0]).strip()].append((str(r[2]).strip(), str(r[4]).strip()))
    tol = st.get('허용오차(원)')
    try:
        tol = float(tol) if tol not in (None, '') else None
    except (TypeError, ValueError):
        tol = None
    have = {sh: raw.get(sh) or [] for sh in ('채권채무', '수익비용', '배당', 'CF내부거래')}
    return dict(dates=dates, accts=dict(accts), cf=dict(cf), tol=tol, have=have)


def map_account(accts, amap, co, name, cat):
    """원천 계정명을 입력 폴더 잔액 시트 계정으로: 같은 이름, 아니면 같은 범주 계정이 하나뿐일 때 그 계정."""
    lst = accts.get(co) or []
    if not lst:
        return name, ''
    n = norm_account(name)
    for a in lst:
        if norm_account(a) == n:
            return a, ''
    same = [a for a in lst if amap.category(co, '', a)[0] == cat]
    if len(same) == 1:
        return same[0], f'계정명 대응({name})'
    return name, '잔액 시트에 같은 계정 없음'
