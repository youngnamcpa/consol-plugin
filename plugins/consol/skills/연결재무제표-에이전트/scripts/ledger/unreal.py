# -*- coding: utf-8 -*-
"""5단계(빈출): 기말 내부재고 미실현(L14), 내부 유형·무형자산 매매(L16·L17), 내부 채권 대손충당금(L24).

재료
  표준 전표 줄과 잔액 줄(draft.load_std), 관계사 거래처 사전(party), 계정 범주(accounts),
  표준/표_<원천>.json 중 재고 명세(매입처별 기말 재고)와 유형자산 명세(취득처, 내용연수, 상각 시작일, 처분일),
  선택: 입력 폴더(기준일 번호, 잔액 계정, 02 미실현_유형자산 기존 행).

미실현_재고(L14)
  매입회사 재고 명세에서 매입처가 연결회사로 확정된 행의 기말 금액을 (판매회사, 매입회사, 재고 계정)별로 더한다.
  외부 매입처, 이름이 비슷한 외부 거래처(후보), 기초에만 있는 행(당기 실현)은 넣지 않는다.
  매출총이익률은 원장만으로 정할 수 없어 늘 여쭙는다. 판매회사 시산표 (매출 - 매출원가) / 매출 은 참고값으로만 보인다.
  당기 내부 매출이 있는데 매입회사 재고 명세가 없으면 기말 잔량을 여쭙는다.
미실현_유형자산(L16·L17)
  판매회사 전표 중 유형·무형자산 대변과 처분손익 줄이 있고 거래 상대가 연결회사인 것(매각). 장부금액 = 자산 대변 - 상각누계액 차변,
  처분손익 = 처분이익 대변 - 처분손실 차변, 매각대금 = 장부금액 + 처분손익. 매입회사 전표의 같은 상대 자산 차변을 금액·일자(31일 안)로 짝짓는다
  (같은 날 여러 자산은 금액이 가까운 순). 내용연수는 매입회사 유형자산 명세(취득처·취득가로 찾음), 토지는 0(비상각), 없으면 여쭙는다.
  외부 처분일(L17): 명세 처분일, 없으면 매입회사 장부에서 그 자산 취득가만큼 자산 대변이 외부 상대로 나간 전표 일자. 입력 시트 기존 행도 본다.
내부충당금(L24)
  채권회사 대손충당금 줄 중 거래처가 연결회사인 것의 기간 증감, 같은 전표 대손상각비 계정. 기초는 충당금 거래처별 잔액명세의 전기이월
  (없으면 공란 = 전기말 이월). 충당금 줄에 거래처가 하나도 없는데(집합 평가) 내부 채권이 있으면 채권 비중 안분 참고값을 붙여 여쭙는다.

scan(work, input_folder=None, answers=None) -> Result
"""
import datetime as dt
import glob
import os
import re
from collections import OrderedDict, defaultdict

from . import draft as D
from . import ic as I
from .accounts import AccountMap, CATEGORIES
from .common import norm_account, parse_date, to_num, co_label, won, josa
from .party import PartyDict

INV_HEAD = ['기준일 번호', '판매회사', '매입회사', '기말 내부매입 재고(표시통화)', '매출총이익률', '재고 계정', '매출원가 계정', '기초 미실현이익(선택, 첫 기준일만)', '적요', '중복 평가충당금(매입회사 장부 재고평가충당금 중 미실현이익 해당분, 기말, 양수, 공란 = 0)', '기초 중복 평가충당금(선택, 첫 기준일만, 기초 미실현이익을 적을 때)']
PPE_HEAD = ['거래번호', '거래일', '판매회사', '매입회사', '매각대금(표시통화)', '판매회사 장부금액(표시통화)', '매입회사 내용연수(월, 0 또는 공란 = 비상각 자산)', '자산 계정', '감가상각누계액 계정(비상각은 공란 가능)', '감가상각비 계정(비상각은 공란 가능)', '처분이익 계정', '적요', '외부 처분일(연결실체 밖으로 팔린 날, 공란 = 보유)', '상각 개시일(매입회사, 공란 = 거래일)', '연결 잔여 내용연수(월, 판매회사 장부금액을 연결에서 상각할 개월, 공란 = 매입회사 내용연수)', '자본화 부대비용(매입회사가 자산에 넣은 이전·설치·운반비 중 연결에서 비용, 표시통화)', '부대비용 연결 비용 계정', '부대비용 자본화일(공란 = 상각 개시일)', '대체일(비상각 자산이 상각 자산으로 바뀐 날, 예: 건설중 완공, 공란 = 대체 없음)', '대체 후 내용연수(월, 대체일부터)', '대체 후 자산 계정(공란 = 자산 계정)']
ALLOW_HEAD = ['기준일 번호', '채권회사', '채무회사', '충당금 계정(채권회사)', '기말 충당금(표시통화, 내부 채권분, 양수)',
              '기초 충당금(표시통화, 공란 = 전기말 이월)', '대손상각비 계정', '적요']
ASSET = ('유형자산', '무형자산')
ACC = '감가상각누계액'
GAIN, LOSS = '유형자산처분이익', '유형자산처분손실'
NONDEP = re.compile(r'토지|건설중인자산|미술품|회원권')
VAT = re.compile(r'부가세|부가가치세|예수')
WINDOW = 31

INV_KIND = re.compile(r'재고')
PPE_KIND = re.compile(r'유형자산|무형자산|자산명세|고정자산|자산대장')
COLS = dict(
    supplier=('매입처', '공급처', '구입처', '매입거래처', '거래처'),
    end=('기말금액', '기말재고', '기말재고금액', '기말잔액', '기말', '장부금액', '금액'),
    open=('기초금액', '기초재고', '기초잔액', '기초'),
    acct=('계정', '계정과목', '재고계정', '자산계정'),
    item=('품목', '품명', '자산명', '자산', '명칭'),
    acq=('취득일', '취득일자', '취득년월일'),
    src=('취득처', '매입처', '구입처', '공급처', '거래처'),
    cost=('취득가액', '취득가', '취득원가', '취득금액'),
    life=('내용연수',),
    dep=('상각개시일', '상각시작일', '상각 시작일', '상각개시', '사용개시일'),
    disp=('처분일', '매각일', '처분일자'),
    disp_to=('처분처', '매각처'),
)


def _key(s):
    return re.sub(r'[\s()（）\[\]]', '', str(s or ''))


def _col(keys, what, exclude=()):
    """머리글 목록에서 what 의 동의어로 시작하거나 같은 열 이름."""
    ks = [k for k in keys if not str(k).startswith('_')]
    for w in COLS[what]:
        for k in ks:
            if _key(k) == _key(w) and k not in exclude:
                return k
    for w in COLS[what]:
        for k in ks:
            if _key(w) in _key(k) and k not in exclude:
                return k
    return None


def _iso(d):
    return d.isoformat() if isinstance(d, (dt.date, dt.datetime)) else (str(d)[:10] if d else None)


def _num(v):
    n, ok = to_num(v)
    return int(round(float(n))) if ok and v not in (None, '') else None


def _pct(v):
    if v in (None, ''):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = float(v)
        return n / 100.0 if n > 1.0 + 1e-9 else n
    if isinstance(v, str) and '%' in v:
        n, ok = to_num(v.replace('%', ''))
        return round(float(n) / 100.0, 10) if ok else None
    n, ok = to_num(v)
    if not ok:
        return None
    n = float(n)
    return round(n / 100.0, 10) if n > 1.0 + 1e-9 else n


def _life_months(v, head):
    """내용연수 칸을 월로. 머리글에 월이 있으면 월, 년이 있으면 년. 둘 다 없으면 50 이하를 년으로 본다. 반환 (월, 비고)."""
    n, ok = to_num(v)
    if not ok or v in (None, ''):
        return None, ''
    n = float(n)
    h = str(head or '')
    if '월' in h:
        return int(round(n)), ''
    if '년' in h:
        return int(round(n * 12)), ''
    if n <= 50:
        return int(round(n * 12)), f'명세 내용연수 {n:g}을 년으로 보고 월로 바꿈'
    return int(round(n)), ''


class Result:
    def __init__(self):
        self.inv, self.ppe, self.allow = [], [], []           # 초안 행 dict(값, 근거, 비고, ...)
        self.inv_basis, self.ppe_basis, self.allow_basis = [], [], []
        self.inv_rows = []                                     # 재고 명세 행 판정
        self.evidence = []                                     # [구분, 회사, 상대, 전표, 일자, 계정, 차변, 대변, 거래처, 적요]
        self.questions = []
        self.gates = []
        self.info = {}


class Scanner:
    def __init__(self, work, input_folder=None, answers=None):
        P = D.paths(work)
        self.P = P
        if not os.path.exists(P['party']):
            raise FileNotFoundError('거래처 사전이 아직 없습니다. 거래처 사전을 먼저 만들어 주시겠어요?')
        self.pd = PartyDict.load(P['party'])
        self.am = AccountMap.load(P['acct_ov'])
        self.J, self.B = D.load_std(work)
        man = D.jload(P['manifest'], {}) or {}
        self.end = parse_date(man.get('기준일'))
        self.start = parse_date(man.get('시작일')) or (dt.date(self.end.year, 1, 1) if self.end else None)
        self.tables = [D.jload(f) for f in sorted(glob.glob(os.path.join(P['std'], '표_*.json')))]
        self.info = I.input_info(input_folder) if input_folder else dict(dates=[], accts={}, cf={}, tol=None, have={})
        self.prev_ppe = []
        if input_folder:
            import consol_io
            raw = consol_io.read_folder(input_folder)
            self.prev_ppe = [list(r) for r in raw.get('미실현_유형자산') or [] if r and r[0]]
        self.K = None
        if self.end and self.end in self.info['dates']:
            self.K = self.info['dates'].index(self.end) + 1
        self.ans = dict(answers or {})
        self.ic = set(self.pd.ic_codes())
        self.res = Result()
        self._cat = {}
        self._tags = {}
        from .equity import Names
        self.names = Names(self.pd)

    # ------------------------------------------------------------ 공통
    def cat(self, co, ln_or_code, name=None):
        if name is None:
            code, name = ln_or_code.acct_code, ln_or_code.acct_name
        else:
            code = ln_or_code
        k = (co, code or '', norm_account(name))
        if k not in self._cat:
            c, _ = self.am.category(co, code, name)
            if c in ('투자주식처분이익', '투자주식처분손실') and re.search(r'유형|무형|고정|설비|자산처분', k[2]):
                c = GAIN if '이익' in c else LOSS
            self._cat[k] = c
        return self._cat[k]

    def cname(self, code):
        c = self.pd.companies.get(code) or {}
        return co_label(code, (c.get('명칭') or [None])[0])

    def ask(self, key, text, about=''):
        if any(q['키'] == key for q in self.res.questions):
            return
        self.res.questions.append(dict(번호=len(self.res.questions) + 1, 키=key, 대상=about, 문구=text))

    def answer(self, key):
        return self.ans.get(key)

    def map_acct(self, co, name, cat):
        a, note = I.map_account(self.info['accts'], self.am, co, name, cat)
        return a, ('' if note == '잔액 시트에 같은 계정 없음' and not self.info['accts'] else note)

    def has_input_acct(self, co, name):
        lst = self.info['accts'].get(co) or []
        return not lst or any(norm_account(a) == norm_account(name) for a in lst)

    def resolve_name(self, book, name):
        t, st = self.pd.resolve(book, '', str(name or ''), '')
        if t == book:
            return None, '자기'
        return (t if t in self.ic else None), st

    def ev(self, what, co, other, lines):
        for ln in lines:
            self.res.evidence.append([what, co, other, ln.ref(), ln.date, ln.acct_name, ln.debit, ln.credit, ln.party_name, ln.memo])

    @staticmethod
    def vouchers(co, lines):
        g = OrderedDict()
        for ln in lines:
            k = ln.voucher_key or f'{co}|{_iso(ln.date) or ""}|일자'
            g.setdefault(k, []).append(ln)
        return g

    def tables_of(self, pat):
        out = []
        for t in self.tables:
            if not t or not t.get('행'):
                continue
            kind = str(t.get('종류') or '')
            keys = set()
            for r in t['행'][:20]:
                keys |= set(r)
            if pat is INV_KIND:
                ok = bool(INV_KIND.search(kind)) or (_col(keys, 'supplier') and _col(keys, 'end') and not _col(keys, 'life'))
            else:
                ok = bool(PPE_KIND.search(kind)) or bool(_col(keys, 'life') and _col(keys, 'cost'))
            if ok and not (pat is INV_KIND and PPE_KIND.search(kind)) and not (pat is PPE_KIND and INV_KIND.search(kind)):
                out.append(t)
        return out

    def tb_ratio(self, co):
        """시산표 매출총이익률 참고값 (매출 - 매출원가) / 매출. 반환 (비율, 매출, 매출원가) 또는 (None, ...)."""
        rev = cogs = 0
        for b in self.B.get(co, []):
            if b.src_kind != 'tb' or not b.is_leaf or (b.as_of not in (None, '') and parse_date(b.as_of) not in (None, self.end)):
                continue
            c = self.cat(co, b.acct_code or '', b.acct_name)
            if c == '매출':
                rev += -(b.close_signed or 0)
            elif c == '매출원가':
                cogs += (b.close_signed or 0)
        if rev > 0:
            return round((rev - cogs) / rev, 4), rev, cogs
        return None, rev, cogs

    # ------------------------------------------------------------ 본 처리
    def run(self):
        self.S = I.collect(self.J, self.pd, self.am)
        self.inventory()
        self.assets()
        self.allowance()
        R = self.res
        R.info['기간'] = (_iso(self.start), _iso(self.end))
        R.info['기준일번호'] = self.K
        if self.K is None:
            q = f'원천 자료 기준일 {_iso(self.end)}이 입력 양식의 몇 번째 기준일인지 알려 주시겠어요?'
            a = self.answer('기준일 번호')
            if a not in (None, ''):
                self.K = int(a)
                R.info['기준일번호'] = self.K
                for r in R.inv + R.allow:
                    r['값'][0] = self.K
            else:
                self.ask('기준일 번호', q)
        self.check()
        return R

    # ------------------------------------------------------------ L14 기말 내부재고
    def inventory(self):
        R = self.res
        sales = defaultdict(int)          # (판매, 매입) 당기 내부 매출(판매회사 장부)
        sref = defaultdict(list)
        for co, xs in self.S.lines.items():
            for x in xs:
                if x.cat == '매출' and x.tgt in self.ic and x.tgt != co:
                    sales[(co, x.tgt)] += x.ln.credit - x.ln.debit
                    if len(sref[(co, x.tgt)]) < 6:
                        sref[(co, x.tgt)].append(x.ln.ref())
        buys = defaultdict(int)           # 매입회사 장부 기준 내부 매입
        for co, xs in self.S.lines.items():
            for x in xs:
                if x.cat in ('매출원가', '매입', '재고자산') and x.tgt in self.ic and x.tgt != co:
                    buys[(x.tgt, co)] += x.ln.debit - x.ln.credit
        have_sched = set()
        found = defaultdict(lambda: dict(amt=0, open=0, rows=[], accts=defaultdict(int)))
        for t in self.tables_of(INV_KIND):
            buyer = t.get('회사')
            if not buyer:
                continue
            have_sched.add(buyer)
            keys = set()
            for r in t['행']:
                keys |= set(r)
            cs, ce, co_, ca, ci = (_col(keys, 'supplier'), _col(keys, 'end'), _col(keys, 'open'), _col(keys, 'acct'), _col(keys, 'item'))
            if ce == co_:
                ce = _col(keys, 'end', exclude=(co_,))
            for r in t['행']:
                sup = r.get(cs) if cs else None
                e = _num(r.get(ce)) if ce else None
                o = _num(r.get(co_)) if co_ else None
                acct = str(r.get(ca) or '').strip() if ca else ''
                if sup in (None, '') or (not e and not o):
                    continue
                seller, st = self.resolve_name(buyer, sup)
                row = dict(매입회사=buyer, 행=f"{r.get('_시트') or ''} {r.get('_행')}행".strip(), 품목=r.get(ci) if ci else None, 매입처=sup,
                           판매회사=seller if st == '확정' else None, 기초=o, 기말=e, 계정=acct)
                if st == '확정' and seller:
                    if e:
                        row['판정'] = '내부 매입, 기말 재고 반영'
                        f = found[(seller, buyer)]
                        f['amt'] += e
                        f['accts'][acct] += e
                        f['rows'].append(row['행'])
                    else:
                        row['판정'] = '내부 매입, 기초에만 있음(당기 실현)'
                    if o:
                        found[(seller, buyer)]['open'] += o
                elif st == '후보' and seller:
                    row['판정'] = f"이름이 비슷한 거래처라 넣지 않음({josa(self.cname(seller), '과', '와')} 같은 회사인지 확인 필요)"
                elif st == '자기':
                    row['판정'] = '자기 회사'
                else:
                    row['판정'] = '외부 매입'
                R.inv_rows.append(row)
        pairs = sorted(set(sales) | set(found) | {k for k, v in buys.items() if v > 0})
        for pair in pairs:
            seller, buyer = pair
            f = found.get(pair)
            ratio, rev, cogs = self.tb_ratio(seller)
            sn, bn = self.cname(seller), self.cname(buyer)
            amt = f['amt'] if f else (0 if buyer in have_sched else None)
            kq = f'재고|{seller}|{buyer}'
            note = []
            if amt is None:
                a = self.answer(kq)
                if a not in (None, ''):
                    amt = _num(a)
                    note.append('기말 재고는 답변 금액')
                else:
                    self.ask(kq, f"{bn}의 기말 재고 중 {sn}에서 산 금액을 알려 주시겠어요? 당기 {sn}의 {bn} 상대 매출은 {won(sales.get(pair, 0))}입니다. "
                                 f"매입처별 기말 재고 명세를 보내 주셔도 됩니다.", buyer)
            basis = dict(판매회사=seller, 매입회사=buyer, 내부매출=sales.get(pair, 0), 내부매입=buys.get(pair, 0), 기말재고=amt,
                         기초재고=(f['open'] if f else None), 참고이익률=ratio, 매출=rev, 매출원가=cogs, 이익률=None, 근거=sref.get(pair, []),
                         명세행=(f['rows'] if f else []), 비고='')
            R.inv_basis.append(basis)
            km = f'이익률|{seller}|{buyer}'
            m = _pct(self.answer(km))
            if not amt:
                basis['비고'] = '기말 내부 재고 없음' if amt == 0 else '기말 재고 확인 필요'
                if amt is None and m is None:
                    ref = f' 참고로 {sn} 시산표 기준 매출총이익률은 {ratio:.1%}입니다.' if ratio is not None else ''
                    self.ask(km, f"{bn}의 기말 재고에 {sn}에서 산 것이 남아 있다면, 그 재고에 적용할 {sn}의 매출총이익률도 알려 주시겠어요?{ref}", seller)
                basis['이익률'] = m
                continue
            if m is None:
                ref = f' 참고로 {sn} 시산표 기준 매출총이익률은 {ratio:.1%}입니다.' if ratio is not None else ''
                self.ask(km, f"{josa(sn, '이', '가')} {bn}에 판 재고 중 기말에 남은 {won(amt)}에 적용할 매출총이익률을 알려 주시겠어요?{ref}", seller)
                note.append('이익률 확인 필요')
            else:
                note.append('이익률은 답변 값')
            basis['이익률'] = m
            accts = (f['accts'] if f else {}) or {'': amt}
            for acct, a_amt in sorted(accts.items(), key=lambda kv: -kv[1]):
                inv_a = acct or self._acct_of(buyer, '재고자산') or '재고자산'
                inv_a, n1 = self.map_acct(buyer, inv_a, '재고자산')
                cogs_a = self._acct_of(seller, '매출원가') or '매출원가'
                cogs_a, n2 = self.map_acct(seller, cogs_a, '매출원가')
                memo = f'내부 재고({sn} 판매, {bn} 보유)'
                R.inv.append(dict(값=[self.K, seller, buyer, a_amt, m, inv_a, cogs_a, None, memo], 근거=basis['근거'] + [f'명세 {x}' for x in basis['명세행'][:4]],
                                  비고=', '.join(x for x in note + [n1, n2] if x), 판매회사=seller, 매입회사=buyer))

    def _acct_of(self, co, cat):
        """회사 장부(전표·시산표)에서 그 범주 계정 이름(가장 많이 쓰인 것)."""
        cnt = defaultdict(int)
        for ln in self.J.get(co, []):
            if self.cat(co, ln) == cat:
                cnt[ln.acct_name] += 1
        for b in self.B.get(co, []):
            if b.src_kind == 'tb' and b.is_leaf and self.cat(co, b.acct_code or '', b.acct_name) == cat:
                cnt[b.acct_name] += 1
        return max(cnt, key=lambda k: cnt[k]) if cnt else None

    # ------------------------------------------------------------ L16·L17 내부 자산 매매
    def _tag(self, co):
        """줄 id -> (대상회사, 판정) (ic.collect 의 판정: 거래처, 적요, 같은 전표 거래처). 거래처 칸이 없는 줄은 적요의 연결회사 이름."""
        if co in self._tags:
            return self._tags[co]
        m = {}
        for ln, cat, t, st, via in self.S.tagged.get(co, []):
            if t and t != co and t in self.ic and (st == '확정' or (st == '후보' and via == '적요')):
                m[id(ln)] = (t, via or '거래처')
            elif t and t != co and t in self.ic and st == '후보':
                m[id(ln)] = (t, '후보')
            elif not t and not (ln.party_code or ln.party_name):
                t2, _k = self.names.find(ln.memo, ln.memo2, ln.sub_acct)
                if t2 and t2 != co and t2 in self.ic:
                    m[id(ln)] = (t2, '적요')
        self._tags[co] = m
        return m

    def _pl(self, co, ln):
        """처분손익으로 볼 손익 줄(감가상각비 제외 수익·비용 범주)."""
        c = self.cat(co, ln)
        return CATEGORIES.get(c, ('',))[0] in ('수익', '비용') and c != '감가상각비'

    @staticmethod
    def _pkey(ln, tag):
        """거래 상대 키: 연결회사로 판정된 줄은 그 회사, 아니면 거래처 칸, 둘 다 없으면 None(어느 묶음에도 붙을 수 있음)."""
        t = tag.get(id(ln))
        if t:
            return ('t', t[0])
        if ln.party_code or ln.party_name:
            return ('p', str(ln.party_code or ''), str(ln.party_name or ''))
        return None

    def _split(self, co, vl, acr, tag):
        """한 묶음에 자산 대변 줄이 여럿이면(같은 날 여러 자산, 번호 없는 원장) 자산 줄마다 차대가 맞는 작은 묶음으로 나눈다.
        자산 줄과 거래처가 같거나 거래처가 없는 줄에서 손익 줄 하나, 상각누계액 줄 하나(선택), 대금 줄 한두 개를 골라 차대 합 0 인 것.
        하나라도 못 나누면 묶음 그대로."""
        from itertools import combinations
        used = set()
        out = []
        for A in sorted(acr, key=lambda x: -(x.credit - x.debit)):
            pa = self._pkey(A, tag)
            pool = [x for x in vl if id(x) not in used and x is not A and x not in acr]
            same = [x for x in pool if self._pkey(x, tag) in (pa, None)]
            gains = [x for x in same if self._pl(co, x)]
            accs = [x for x in same if self.cat(co, x) == ACC]
            cash = [x for x in same if x not in gains and x not in accs and self.cat(co, x) not in ASSET]
            hit = None
            for g in gains + [None]:
                for a in accs + [None]:
                    for n in (1, 2):
                        for cs in combinations(cash, n):
                            sub = [A] + [x for x in (g, a) if x is not None] + list(cs)
                            if sum(x.debit - x.credit for x in sub) == 0:
                                hit = sub
                                break
                        if hit:
                            break
                    if hit:
                        break
                if hit:
                    break
            if not hit:
                return [vl]
            used |= {id(x) for x in hit}
            out.append(hit)
        return out

    def _sales(self):
        out = []
        for co, lines in self.J.items():
            tag = self._tag(co)
            for key, vl0 in self.vouchers(co, lines).items():
                acr0 = [ln for ln in vl0 if self.cat(co, ln) in ASSET and ln.credit > ln.debit]
                if not acr0 or any(self.cat(co, ln) in ('투자주식',) for ln in vl0):
                    continue
                by_date = key.endswith('|일자')
                subs = self._split(co, vl0, acr0, tag) if (len(acr0) > 1 or by_date) else [vl0]
                for vl in subs:
                    cats = [(ln, self.cat(co, ln)) for ln in vl]
                    acr = [ln for ln, c in cats if c in ASSET and ln.credit > ln.debit]
                    gl = [ln for ln in vl if self._pl(co, ln)]
                    if not acr or not gl:
                        continue
                    ts = [tag[id(ln)] for ln in vl if id(ln) in tag]
                    sure = [t for t, how in ts if how != '후보']
                    if not sure and any((ln.party_code or ln.party_name) for ln in vl):
                        continue                    # 외부 거래처에 판 것
                    buyer = max(set(sure), key=sure.count) if sure else None
                    accs = [ln for ln, c in cats if c == ACC]
                    cost = sum(ln.credit - ln.debit for ln in acr)
                    acc = sum(ln.debit - ln.credit for ln in accs)
                    gain = sum(ln.credit - ln.debit for ln in gl)
                    book = cost - acc
                    vat = sum(ln.credit - ln.debit for ln, c in cats if VAT.search(ln.acct_name or '') and c not in ASSET)
                    recv = sum(ln.debit - ln.credit for ln, c in cats if ln not in acr + accs + gl and not VAT.search(ln.acct_name or '')
                               and c not in ASSET)
                    gname = gl[0].acct_name if len({g.acct_name for g in gl}) == 1 else max(gl, key=lambda g: abs(g.credit - g.debit)).acct_name
                    out.append(dict(판매=co, 매입=buyer, 일자=min(ln.date for ln in vl if ln.date), 전표=key, 자산계정=acr[0].acct_name,
                                    자산범주=self.cat(co, acr[0]), 원가=cost, 누계=acc, 장부=book, 손익=gain, 대금=book + gain, 받은돈=recv, 부가세=vat,
                                    손익계정=gname, 자산명=acr[0].acct_name, lines=vl, how=next((h for t, h in ts if t == buyer), '거래처') if buyer else '',
                                    나눔=len(subs) > 1))
        return out

    def _buys(self):
        out = []
        for co, lines in self.J.items():
            tag = self._tag(co)
            for key, vl in self.vouchers(co, lines).items():
                adr = [ln for ln in vl if self.cat(co, ln) in ASSET and ln.debit > ln.credit]
                if not adr or any(self._pl(co, ln) and self.cat(co, ln) in (GAIN, LOSS, '투자주식처분이익', '투자주식처분손실') for ln in vl):
                    continue
                ts = [tag[id(ln)][0] for ln in vl if id(ln) in tag and tag[id(ln)][1] != '후보']
                if not ts:
                    continue
                seller = max(set(ts), key=ts.count)
                for ln in adr:
                    out.append(dict(매입=co, 판매=seller, 일자=ln.date, 금액=ln.debit - ln.credit, 계정=ln.acct_name, 전표=key, lines=vl, 쓰임=False))
        return out

    def _sched_assets(self):
        out = []
        for t in self.tables_of(PPE_KIND):
            co = t.get('회사')
            keys = set()
            for r in t['행']:
                keys |= set(r)
            c = {k: _col(keys, k) for k in ('item', 'acct', 'acq', 'src', 'cost', 'life', 'dep', 'disp', 'disp_to')}
            for r in t['행']:
                src = r.get(c['src']) if c['src'] else None
                seller, st = self.resolve_name(co, src) if src else (None, '')
                life, lnote = _life_months(r.get(c['life']), c['life']) if c['life'] else (None, '')
                out.append(dict(회사=co, 이름=r.get(c['item']) if c['item'] else None, 계정=r.get(c['acct']) if c['acct'] else None,
                                취득일=parse_date(r.get(c['acq'])) if c['acq'] else None, 취득처=src, 판매=seller if st == '확정' else None,
                                취득가=_num(r.get(c['cost'])) if c['cost'] else None, 내용연수=life, 내용연수비고=lnote,
                                상각시작=parse_date(r.get(c['dep'])) if c['dep'] else None, 처분일=parse_date(r.get(c['disp'])) if c['disp'] else None,
                                처분처=r.get(c['disp_to']) if c['disp_to'] else None, 행=f"{r.get('_시트') or ''} {r.get('_행')}행".strip(), 쓰임=False))
        return out

    def _ext_disposal(self, co, acct, cost, after):
        """매입회사 장부에서 그 자산 취득가만큼 자산 대변이 외부 상대(연결회사 아님)로 나간 첫 전표."""
        tag = self._tag(co)
        for key, vl in self.vouchers(co, self.J.get(co, [])).items():
            for ln in vl:
                if self.cat(co, ln) in ASSET and ln.credit - ln.debit == cost and ln.date and (after is None or ln.date > after):
                    if any(id(x) in tag and tag[id(x)][1] != '후보' for x in vl):
                        continue
                    return ln.date, vl
        return None, None

    def assets(self):
        R = self.res
        allsales = sorted(self._sales(), key=lambda s: (s['일자'], s['판매'], s['전표']))
        buys = self._buys()
        sched = self._sched_assets()
        prev = {}
        for r in self.prev_ppe:
            d = parse_date(r[1])
            prev[(_iso(d), str(r[2]), str(r[3]), _num(r[4]))] = r
        pairs = []
        for s in [x for x in allsales if x['매입']]:
            # 매입회사 취득 전표: 같은 상대, 31일 안, 금액이 가까운 순
            cands = [b for b in buys if not b['쓰임'] and b['매입'] == s['매입'] and b['판매'] == s['판매'] and b['일자'] and
                     abs((b['일자'] - s['일자']).days) <= WINDOW]
            cands.sort(key=lambda b: (abs(b['금액'] - s['대금']), abs((b['일자'] - s['일자']).days)))
            b = cands[0] if cands else None
            if b is not None and abs(b['금액'] - s['대금']) > max(s['대금'] * 0.2, 1):
                b = None
            if b is not None:
                b['쓰임'] = True
            pairs.append((s, b))
        # 판매회사 장부에 상대가 보이지 않는 매각: 매입회사 장부의 연결회사 상대 취득과 금액이 같고 31일 안이면 짝(상대는 매입회사 장부로 판단)
        loose = [x for x in allsales if not x['매입']]
        for b in buys:
            if b['쓰임']:
                continue
            u = [x for x in loose if not x.get('쓰임') and x['판매'] == b['판매'] and x['대금'] == b['금액'] and b['일자'] and
                 abs((b['일자'] - x['일자']).days) <= WINDOW]
            if len(u) == 1:
                u[0].update(매입=b['매입'], how='매입회사 장부', 쓰임=True)
                b['쓰임'] = True
                pairs.append((u[0], b))
        pairs.sort(key=lambda sb: (sb[0]['일자'], sb[0]['판매'], sb[0]['전표']))
        nseq = defaultdict(int)
        for s, b in pairs:
            seller, buyer = s['판매'], s['매입']
            sn, bn = self.cname(seller), self.cname(buyer)
            notes = []
            # 명세(매입회사): 취득처가 판매회사, 취득가가 매입 금액
            want = b['금액'] if b else s['대금']
            sc = [x for x in sched if not x['쓰임'] and x['회사'] == buyer and (x['판매'] == seller or x['판매'] is None) and x['취득가'] in (want, s['대금'])]
            sc.sort(key=lambda x: (x['판매'] != seller, abs(((x['취득일'] or s['일자']) - s['일자']).days)))
            srow = sc[0] if sc else None
            if srow is not None:
                srow['쓰임'] = True
            # 자산 계정(매입회사)
            a_name = b['계정'] if b else s['자산계정']
            a_cat = self.cat(buyer, '', a_name) if b else s['자산범주']
            asset_a, n1 = self.map_acct(buyer, a_name, a_cat if a_cat in ASSET else '유형자산')
            nondep = bool(NONDEP.search(norm_account(a_name)) or NONDEP.search(str(s['자산명'] or '')))
            life = None
            if nondep:
                life = 0
                notes.append('토지 등 비상각 자산으로 봄')
            elif srow is not None and srow['내용연수'] is not None:
                life = srow['내용연수']
                notes.append('내용연수는 매입회사 유형자산 명세')
                if srow['내용연수비고']:
                    notes.append(srow['내용연수비고'])
            # 거래번호: 입력 시트 같은 거래가 있으면 그 번호
            pk = (_iso(s['일자']), seller, buyer, s['대금'])
            old = prev.get(pk)
            if old is not None:
                tno = str(old[0])
                notes.append('입력 시트에 같은 거래 있음')
                if life is None and old[6] not in (None, ''):
                    life = int(float(old[6]))
            else:
                nseq[s['일자'].year] += 1
                tno = f"U{s['일자'].strftime('%Y%m%d')}-{nseq[s['일자'].year]:02d}"
            kq = f'내용연수|{tno}'
            if life is None:
                a = self.answer(kq)
                if a not in (None, ''):
                    life = int(float(a))
                    notes.append('내용연수는 답변 값')
                else:
                    self.ask(kq, f"{josa(bn, '이', '가')} {_iso(s['일자'])} {sn}에서 산 {s['자산명'] or a_name} {won(want)}의 내용연수(월)를 알려 주시겠어요? "
                                 f"상각 시작일이 거래일과 다르면 그 날짜도 함께 알려 주시겠어요?", buyer)
                    notes.append('내용연수 확인 필요')
            if srow is not None and srow['상각시작'] and srow['상각시작'] != s['일자'] and life:
                notes.append(f"상각 시작일 {_iso(srow['상각시작'])}(거래일과 다름, 확인 필요)")
            if b is None:
                notes.append('매입회사 장부에서 취득 전표를 찾지 못함(확인 필요)')
            elif b['금액'] != s['대금']:
                notes.append(f"매입회사 취득가 {won(b['금액'])}와 차이 {won(b['금액'] - s['대금'])}(부가세·부대비용 확인 필요)")
            if s['받은돈'] and s['받은돈'] != s['대금'] and s['받은돈'] != s['대금'] + s['부가세']:
                notes.append(f"받은 대금 {won(s['받은돈'])}이 장부금액과 처분손익 합과 다름(확인 필요)")
            if s['손익'] < 0:
                notes.append('처분손실(손상 징후인지 확인 필요)')
            if s['how'] == '적요':
                notes.append('거래 상대는 적요로 판단')
            elif s['how'] == '매입회사 장부':
                notes.append('판매회사 장부에 거래 상대가 없어 매입회사 장부로 판단(확인 필요)')
            # 상각 계정(매입회사)
            dep_acc = dep_exp = None
            if life:
                acc_src = self._acct_of(buyer, ACC)
                dep_acc = None
                if acc_src:
                    m_acc, _ = self.map_acct(buyer, acc_src, ACC)
                    if self.has_input_acct(buyer, m_acc) and self.cat(buyer, '', m_acc) == ACC:
                        dep_acc = m_acc
                dep_acc = dep_acc or asset_a
                exp_src = self._acct_of(buyer, '감가상각비') or '감가상각비'
                dep_exp, _ = self.map_acct(buyer, exp_src, '감가상각비')
            gain_a, n3 = self.map_acct(seller, s['손익계정'], self.cat(seller, '', s['손익계정']))
            # 외부 처분일(L17)
            ext = srow['처분일'] if srow is not None and srow['처분일'] else None
            if ext is None and b is not None:
                ext, vl2 = self._ext_disposal(buyer, b['계정'], b['금액'], b['일자'])
                if ext:
                    self.ev('외부 처분', buyer, '', vl2)
                    notes.append('외부 처분일은 매입회사 처분 전표')
            elif ext:
                notes.append('외부 처분일은 매입회사 명세')
            kind_w = f"{'무형' if s['자산범주'] == '무형자산' else '유형'}자산"
            nm_ = s['자산명'] or a_name
            memo = f'내부 {kind_w} 매매' + (f'({nm_})' if nm_ and nm_ != kind_w else '')
            val = [tno, _iso(s['일자']), seller, buyer, s['대금'], s['장부'], life, asset_a, dep_acc, dep_exp, gain_a, memo, _iso(ext)]
            refs = list(OrderedDict.fromkeys([ln.ref() for ln in s['lines']] + ([ln.ref() for ln in b['lines']] if b else [])))
            R.ppe.append(dict(값=val, 근거=refs[:8], 비고=', '.join(x for x in notes + [n1, n3] if x), 판매회사=seller, 매입회사=buyer))
            R.ppe_basis.append(dict(거래번호=tno, 거래일=s['일자'], 판매회사=seller, 매입회사=buyer, 자산=s['자산명'] or a_name, 원가=s['원가'], 누계=s['누계'],
                                    장부=s['장부'], 손익=s['손익'], 대금=s['대금'], 취득가=b['금액'] if b else None, 취득일=b['일자'] if b else None,
                                    명세=srow['행'] if srow else None, 내용연수=life, 상각시작=srow['상각시작'] if srow else None, 외부처분=ext, 비고=val[11]))
            self.ev(f"매각 {_iso(s['일자'])}", seller, buyer, s['lines'])
            if b:
                self.ev(f"취득 {_iso(b['일자'])}", buyer, seller, b['lines'])
        # 입력 시트의 이전 내부 매매: 이번 기간 외부 처분(L17)
        for r in self.prev_ppe:
            d = parse_date(r[1])
            if not d or (self.start and d >= self.start) or (len(r) > 12 and r[12] not in (None, '')):
                continue
            buyer, price = str(r[3]), _num(r[4])
            srow = next((x for x in sched if x['회사'] == buyer and x['취득가'] == price and x['처분일'] and
                         (not self.start or x['처분일'] >= self.start)), None)
            ext, vl2 = (srow['처분일'], None) if srow else self._ext_disposal(buyer, None, price, d)
            if not ext or (self.start and ext < self.start) or (self.end and ext > self.end):
                continue
            val = list(r) + [None] * (13 - len(r))
            val = val[:13]
            val[1] = _iso(d)
            val[12] = _iso(ext)
            if vl2:
                self.ev('외부 처분', buyer, '', vl2)
            R.ppe.append(dict(값=val, 근거=[ln.ref() for ln in (vl2 or [])][:6] or ([f"명세 {srow['행']}"] if srow else []),
                              비고='전기 이전 내부 매매 자산의 외부 처분(입력 시트 행의 외부 처분일만 채움)', 판매회사=str(r[2]), 매입회사=buyer, 채움=True))
            R.ppe_basis.append(dict(거래번호=str(r[0]), 거래일=d, 판매회사=str(r[2]), 매입회사=buyer, 자산=r[11] if len(r) > 11 else '', 원가=None, 누계=None,
                                    장부=_num(r[5]), 손익=None, 대금=price, 취득가=price, 취득일=d, 명세=srow['행'] if srow else None,
                                    내용연수=r[6], 상각시작=None, 외부처분=ext, 비고='전기 이전 거래의 외부 처분'))

    # ------------------------------------------------------------ L24 내부 채권 대손충당금
    def allowance(self):
        R = self.res
        mv = defaultdict(lambda: dict(move=0, refs=[], exp=defaultdict(int), acct=None, lines=[]))
        has_party = defaultdict(bool)
        for co, lines in self.J.items():
            tag = self._tag(co)
            for key, vl in self.vouchers(co, lines).items():
                al = [ln for ln in vl if self.cat(co, ln) == '대손충당금']
                if not al:
                    continue
                for ln in al:
                    if ln.party_code or ln.party_name:
                        has_party[co] = True
                    t = tag.get(id(ln))
                    if not t or t[1] == '후보':
                        continue
                    m = mv[(co, t[0])]
                    m['move'] += ln.credit - ln.debit
                    m['acct'] = m['acct'] or ln.acct_name
                    m['lines'].append(ln)
                    if len(m['refs']) < 6 and ln.ref() not in m['refs']:
                        m['refs'].append(ln.ref())
                    for e in vl:
                        if self.cat(co, e) == '대손상각비':
                            m['exp'][e.acct_name] += e.debit - e.credit
        # 거래처별 잔액명세(충당금)
        sched = defaultdict(lambda: dict(open=None, close=None, rows=[]))
        covered = set()
        for co, bals in self.B.items():
            pb = [b for b in bals if b.src_kind == 'party_balance' and self.cat(co, b.acct_code or '', b.acct_name) == '대손충당금']
            if not pb:
                continue
            covered.add(co)
            md = I._sched_mode(bals, pb[0].acct_norm, sum(b.close_signed or 0 for b in pb))
            for b in pb:
                t, st = self.resolve_name(co, b.party_name) if not b.party_code else self.pd.resolve(co, b.party_code, b.party_name, b.party_brn)
                if st != '확정' or not t or t == co or t not in self.ic:
                    continue
                f = (lambda v: None if v in (None, '') else (-v if md == 'signed' else (v if md == 'neg' else abs(v))))
                s = sched[(co, t)]
                c, o = f(b.close_signed), f(b.open_signed)
                s['close'] = (s['close'] or 0) + (c or 0)
                if o is not None:
                    s['open'] = (s['open'] or 0) + o
                s['rows'].append(f'{b.src_id}:{b.src_sheet}:{b.src_row}')
                s['acct'] = b.acct_name
        bs = {(it['co'], it['tgt']): it for it in I.bs_items(self.S, self.B, self.pd, self.am) if it['cat'] in ('매출채권', '미수금', '대여금', '미수수익')}
        recv = defaultdict(int)
        for (co, t), it in bs.items():
            recv[(co, t)] += it['amt']
        for k in sorted(set(mv) | {k for k, v in sched.items() if v['close'] or v['open']}):
            co, t = k
            m = mv.get(k) or dict(move=0, refs=[], exp={}, acct=None, lines=[])
            s = sched.get(k)
            notes = []
            if s is not None and s['open'] is not None:
                opn, how = s['open'], '명세 전기이월'
            elif s is not None and s['close'] is not None:
                opn, how = s['close'] - m['move'], '명세 기말 역산'
            elif co in covered:
                opn, how = 0, '명세에 없음(기초 0)'
            else:
                opn, how = None, '기초 자료 없음'
            close = (opn or 0) + m['move']
            if s is not None and s['close'] is not None and opn is not None and s['close'] != close:
                notes.append(f"명세 기말 {won(s['close'])}과 장부 {won(close)} 차이(확인 필요)")
            if opn is None:
                kq = f'기초충당금|{co}|{t}'
                a = self.answer(kq)
                if a not in (None, ''):
                    opn = _num(a)
                    close = opn + m['move']
                    notes.append('기초 충당금은 답변 값')
                else:
                    notes.append('기초 충당금 자료가 없어 당기 증감만 기말로 둠(확인 필요)')
                    self.ask(kq, f"{self.cname(co)}의 {self.cname(t)} 채권 대손충당금 전기말 잔액을 알려 주시겠어요? 당기 증감은 {won(m['move'])}입니다. "
                                 f"충당금 거래처별 잔액명세를 보내 주셔도 됩니다.", co)
            acct = m['acct'] or (s or {}).get('acct') or '대손충당금'
            acct_m, n1 = self.map_acct(co, acct, '대손충당금')
            exp_src = max(m['exp'], key=lambda e: abs(m['exp'][e])) if m['exp'] else (self._acct_of(co, '대손상각비') or '대손상각비')
            exp_m, n2 = self.map_acct(co, exp_src, '대손상각비')
            if close < 0:
                notes.append('충당금 잔액이 음수(확인 필요)')
            rv = recv.get(k)
            if rv is not None and close > rv:
                notes.append(f'내부 채권 {won(rv)}보다 큼(확인 필요)')
            memo = f'내부 채권 대손충당금({self.cname(t)})'
            val = [self.K, co, t, acct_m, close, opn, exp_m, memo]
            R.allow.append(dict(값=val, 근거=m['refs'] + [f'명세 {x}' for x in (s or {}).get('rows', [])[:3]], 비고=', '.join(x for x in notes + [n1, n2] if x),
                                채권회사=co, 채무회사=t))
            R.allow_basis.append(dict(채권회사=co, 채무회사=t, 내부채권=rv, 기초=opn, 증감=m['move'], 기말=close, 대손상각비=sum(m['exp'].values()) if m['exp'] else 0,
                                      기초출처=how, 명세기말=(s or {}).get('close'), 비고=val[7]))
            self.ev('대손충당금', co, t, m['lines'])
        # 집합 평가(충당금 줄에 거래처가 없음): 내부 채권이 있으면 안분 참고값을 붙여 여쭙는다
        for co in sorted(self.J):
            if has_party[co] or co in covered or any(k[0] == co for k in mv):
                continue
            tot_allow = 0
            for b in self.B.get(co, []):
                if b.src_kind == 'tb' and b.is_leaf and self.cat(co, b.acct_code or '', b.acct_name) == '대손충당금':
                    tot_allow += -(b.close_signed or 0)
            if tot_allow <= 0:
                continue
            tot_recv = 0
            for b in self.B.get(co, []):
                if b.src_kind == 'tb' and b.is_leaf and self.cat(co, b.acct_code or '', b.acct_name) in ('매출채권', '미수금', '대여금', '미수수익'):
                    tot_recv += b.close_signed or 0
            for (c2, t), rv in sorted(recv.items()):
                if c2 != co or rv <= 0:
                    continue
                est = int(round(tot_allow * rv / tot_recv)) if tot_recv > 0 else None
                kq = f'충당금|{co}|{t}'
                a = self.answer(kq)
                ref = f' 채권 비중으로 나누면 약 {won(est)}입니다(추정치).' if est else ''
                if a not in (None, ''):
                    amt = _num(a)
                    exp_m, _ = self.map_acct(co, self._acct_of(co, '대손상각비') or '대손상각비', '대손상각비')
                    acct_m, _ = self.map_acct(co, self._acct_of(co, '대손충당금') or '대손충당금', '대손충당금')
                    R.allow.append(dict(값=[self.K, co, t, acct_m, amt, None, exp_m, f'내부 채권 대손충당금({self.cname(t)})'], 근거=[],
                                        비고='집합 평가 충당금 중 내부 채권분(답변 값), 기초는 전기말 이월', 채권회사=co, 채무회사=t))
                    continue
                self.ask(kq, f"{self.cname(co)}의 대손충당금 {won(tot_allow)}은 거래처별 금액이 없습니다. {self.cname(t)} 채권 {won(rv)}에 대한 충당금이 "
                             f"얼마인지 알려 주시겠어요?{ref}", co)
                R.allow_basis.append(dict(채권회사=co, 채무회사=t, 내부채권=rv, 기초=None, 증감=None, 기말=None, 대손상각비=None, 기초출처='집합 평가',
                                          명세기말=None, 비고=f'집합 평가 안분 참고값 {won(est)}' if est else '집합 평가'))

    # ------------------------------------------------------------ 자체 검증
    def check(self):
        R = self.res
        g = R.gates
        bad = [r for r in R.inv + R.ppe + R.allow if not r['근거']]
        g.append(dict(내용='초안 행마다 근거 전표 또는 명세 행', 결과='PASS' if not bad else 'FAIL', 상세=f'근거 없는 행 {len(bad)}건'))
        inv_ok = all(sum(r['값'][3] for r in R.inv if r['판매회사'] == b['판매회사'] and r['매입회사'] == b['매입회사']) == (b['기말재고'] or 0)
                     for b in R.inv_basis if b['기말재고'])
        g.append(dict(내용='미실현 재고 초안 합 = 명세 내부 매입 기말 재고', 결과='PASS' if inv_ok else 'FAIL', 상세=f'{len(R.inv)}행'))
        ints = all(isinstance(v, int) for r in R.inv for v in (r['값'][3],)) and \
            all(isinstance(v, int) for r in R.ppe for v in (r['값'][4], r['값'][5]) if v is not None)
        g.append(dict(내용='초안 금액 정수 원', 결과='PASS' if ints else 'FAIL', 상세=''))
        ids = [r['값'][0] for r in R.ppe]
        g.append(dict(내용='거래번호 중복 없음', 결과='PASS' if len(ids) == len(set(ids)) else 'FAIL', 상세=''))


def scan(work, input_folder=None, answers=None):
    s = Scanner(work, input_folder, answers)
    return s.run()
