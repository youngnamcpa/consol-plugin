# -*- coding: utf-8 -*-
"""G4 불변식용 시드 고정 무작위 합성 생성기(표준 라이브러리만).

회사마다 복식부기 원장을 돌려 입력을 만든다. 그래서 생성 입력은 항상 회계적으로 일관된다.
  - 회사별 기준일별 시산 대차 일치(마감전), 이익잉여금 = 기초 - 당기 배당
  - 기간 연결: 기말 잔액 = 다음 연도 기초, 회사 CF 기초현금 + 활동 합계 = 기말현금
  - 내부거래 양쪽 금액 일치(표시통화), 배당 지급 = 수취, 지배기업 장부 투자주식 = 취득대가 + 지분변동

시드로 정하는 것
  회사 수 2~5(지배기업 포함), 종속기업·관계기업 구분, 지분율, 기능통화(원화, USD, EUR), 취득일(1차연도 1월 1일 또는 7월 1일),
  세율, 내부거래(재고 미실현, 유형자산 미실현, 채권채무, 대여금·이자, 배당), PPA(토지 비상각, 건물 상각),
  지분변동 이벤트(추가취득, 일부처분, 유상증자), 다단계 소유(지배기업 - 종속 - 손자), 관계기업·공동기업,
  투자 일시적차이 이연법인세, 기타포괄손익(공정가치 금융자산), 적용기준(K-IFRS, 일반기업회계기준), 1~3개년
  종속기업 우선주(타인 보유, 누적·비누적, 참가·비참가), 이전대가 구성(현금 + 조건부대가 부채, 자본화 취득관련원가).
  이 둘은 별도 난수열(r2)로 뽑아 종전 시드의 입력은 그대로다(기능이 꺼진 시드)

변형(같은 시드, 조건만 강제): gen(seed, force=dict(...))
  full_own=True  지분율 전부 100%, 지분변동 없음        one_ccy=True  전부 원화
  no_ic=True     내부거래(배당 포함) 없음                features={...}  기능 켜기·끄기(최소 재현, G8 기준 입력)

usage
  python synth_random.py <시드> <출력 spec.json> [--force full_own,one_ccy,no_ic] [--materialize <입력 폴더>]
"""
import datetime as dt
import json
import random
import sys

FEATURES = ('foreign', 'ppa', 'ic_inv', 'ic_bal', 'ic_loan', 'ic_ppe', 'div', 'events', 'multi', 'assoc', 'oci', 'outside', 'kgaap',
            'bargain', 'midyear', 'pref', 'cc')
GAAP_KEY = '적용기준(K-IFRS/일반기업회계기준, 공란 = K-IFRS)'
RATE0 = {'USD': 1300, 'EUR': 1450}

ASSET, LIAB, EQ, RE, OCI, REV, EXP = '자산', '부채', '자본-기타', '자본-이익잉여금', '자본-OCI누계', '수익', '비용'
# 계정: (공시계정, 유형)
ACC = {
    '현금': ('현금및현금성자산', ASSET), '매출채권': ('매출채권', ASSET), '단기대여금': ('단기대여금', ASSET), '재고자산': ('재고자산', ASSET),
    '공정가치금융자산': ('기타금융자산', ASSET), '유형자산': ('유형자산', ASSET), '종속기업투자': ('종속기업투자', ASSET),
    '관계기업투자': ('관계기업투자', ASSET),
    '매입채무': ('매입채무', LIAB), '차입금': ('차입금', LIAB),
    '자본금': ('자본금', EQ), '이익잉여금': ('이익잉여금', RE), '금융자산평가이익': ('금융자산평가손익누계', OCI),
    '매출': ('매출액', REV), '매출원가': ('매출원가', EXP), '판매관리비': ('판매비와관리비', EXP), '감가상각비': ('판매비와관리비', EXP),
    '이자수익': ('금융수익', REV), '배당금수익': ('금융수익', REV), '이자비용': ('금융비용', EXP), '유형자산처분이익': ('기타수익', REV),
    '종속기업투자처분이익': ('기타수익', REV), '법인세비용': ('법인세비용', EXP),
}
SIGN = {ASSET: 1, EXP: 1, LIAB: -1, EQ: -1, RE: -1, OCI: -1, REV: -1}
DISC = [('현금및현금성자산', '유동자산', 1, ''), ('매출채권', '유동자산', 2, ''), ('단기대여금', '유동자산', 3, ''), ('재고자산', '유동자산', 4, ''),
        ('기타금융자산', '비유동자산', 5, ''), ('유형자산', '비유동자산', 6, ''), ('영업권', '비유동자산', 7, ''),
        ('종속기업투자', '비유동자산', 8, ''), ('관계기업투자', '비유동자산', 9, ''), ('이연법인세자산', '비유동자산', 10, ''),
        ('매입채무', '유동부채', 11, ''), ('차입금', '유동부채', 12, ''), ('이연법인세부채', '비유동부채', 13, ''),
        ('자본금', '자본금', 14, ''), ('기타포괄손익누계액', '기타포괄손익누계액', 15, '재분류'),
        ('금융자산평가손익누계', '기타포괄손익누계액', 16, '비재분류'), ('이익잉여금', '이익잉여금', 17, ''),
        ('매출액', '매출액', 20, ''), ('매출원가', '매출원가', 21, ''), ('판매비와관리비', '판매비와관리비', 22, ''), ('기타수익', '기타수익', 23, ''),
        ('금융수익', '금융수익', 24, ''), ('금융비용', '금융비용', 25, ''), ('지분법손익', '지분법손익', 26, ''), ('법인세비용', '법인세비용', 27, '')]
# 금액 칸(1부터): 배율 변형용
MONEY = {'회사': (9, 12, 14, 16), '취득시 자본': (3,), '잔액': tuple(range(5, 11)), 'CF': (6,), '채권채무': (4, 7), '수익비용': (4, 7),
         '미실현_재고': (4, 8), '미실현_유형자산': (5, 6), '배당': (4, 5), 'CF내부거래': (5,), 'PPA': (4,), '개시자본': (3,),
         '지분변동': (6, 8, 11), '관계기업': (3, 4, 5, 6, 7, 8, 9, 11, 13, 15, 17), '소유관계': (8, 9, 13), '수기조정': (7, 8),
         '우선주': (9, 10, 11, 12, 15, 16), '우선주기간': (3, 4, 5, 6), '취득대가': (3,), '조건부대가': (3, 4)}
# 기준일 번호 칸(1부터): 단년 변형용
KCOL = {'CF': 2, '채권채무': 1, '수익비용': 1, '미실현_재고': 1, '배당': 1, 'CF내부거래': 1, '환율': 2, '수기조정': 1, '관계기업': 2,
        '개시자본': 1, '지분법': 2, '우선주기간': 2, '조건부대가': 2}
D = dt.date


class Book:
    """회사 원장(기능통화, 차변 +). 금액은 모두 정수."""

    def __init__(self, code, ccy, tax):
        self.code, self.ccy, self.tax = code, ccy, tax
        self.bal = {}
        self.cf = []             # (활동, 구분, 항목, 금액, 태그, 대상) 당기
        self.adj = {}            # 영업 조정 항목별 금액
        self.snap_norm = {}      # 연도별 {계정: 정상잔액}
        self.wc = {}             # 연도별 운전자본 계정 잔액(차변 +)
        self.cfs = {}            # 연도별 CF 행
        self.cash0 = 0
        self.started = None

    def post(self, lines):
        assert sum(lines.values()) == 0, (self.code, lines)
        for a, v in lines.items():
            assert isinstance(v, int), (self.code, a, v)
            self.bal[a] = self.bal.get(a, 0) + v

    def g(self, a):
        return self.bal.get(a, 0)

    def pl(self, a):
        return SIGN[ACC[a][1]] * self.g(a)


class Gen:
    def __init__(self, seed, force=None):
        self.seed = seed
        self.r = random.Random(seed)
        self.r2 = random.Random(seed * 104729 + 7)      # 우선주·조건부대가(U19, U15) 전용: 종전 난수 흐름 유지
        self.force = dict(force or {})

    # ------------------------------------------------------------------ 도우미
    def on(self, feat, p):
        """기능 추첨. 난수는 항상 한 번 뽑아 변형 사이 난수 흐름을 맞춘다."""
        x = self.r.random() < p
        fs = self.force.get('features') or {}
        if feat in fs:
            return bool(fs[feat])
        return x

    def amt(self, ccy, x_m, q=None):
        """원화 백만원 단위 크기 x_m 을 기능통화 정수 금액으로(원화 천원, 외화 100 단위)."""
        if ccy == 'KRW':
            return int(round(x_m * 1000)) * 1000
        return int(round(x_m * 1e6 / RATE0[ccy] / 100)) * 100

    def u(self, ccy, lo, hi):
        return self.amt(ccy, self.r.uniform(lo, hi))

    # ------------------------------------------------------------------ 구조
    def build(self):
        r = self.r
        F = self.force
        self.n_years = r.choice([1, 2, 2, 3, 3])
        if F.get('years'):
            self.n_years = F['years']
        self.kgaap = self.on('kgaap', 0.3)
        n_cos = r.randint(2, 5)
        if F.get('n_cos'):
            n_cos = F['n_cos']
        self.Y1 = 2024
        self.dates = [D(self.Y1 + y, 12, 31) for y in range(self.n_years)]
        midyear = self.on('midyear', 0.4)
        foreign = self.on('foreign', 0.45) and not F.get('one_ccy')
        assoc_on = self.on('assoc', 0.3)
        multi_on = self.on('multi', 0.25)
        self.cos = [dict(code='P', kind='지배', ccy='KRW', tax=r.choice([0, 0.1, 0.2, 0.22]), share=1.0, holder=None)]
        others = n_cos - 1
        n_assoc = 1 if (assoc_on and others >= 2) or (assoc_on and others == 1 and False) else 0
        n_sub = others - n_assoc
        ccys = ['USD', 'EUR']
        for i in range(n_sub):
            code = f'S{i + 1}'
            ccy = 'KRW'
            x = r.random()
            if foreign and x < 0.5:
                ccy = ccys[r.randrange(2)]
            else:
                r.randrange(2)
            share = r.choice([0.55, 0.6, 0.65, 0.7, 0.75, 0.8, 0.85, 0.9, 1.0])
            if F.get('full_own'):
                share = 1.0
            acq = D(self.Y1, 7, 1) if (midyear and r.random() < 0.5) else D(self.Y1, 1, 1)
            self.cos.append(dict(code=code, kind='종속', ccy=ccy, tax=r.choice([0, 0.1, 0.2, 0.21]), share=share, holder='P', acq=acq))
        for i in range(n_assoc):
            q = r.choice([0.2, 0.25, 0.3, 0.35, 0.4, 0.45])
            acq = D(self.Y1, 7, 1) if (midyear and r.random() < 0.5) else D(self.Y1, 1, 1)
            self.cos.append(dict(code=f'A{i + 1}', kind=r.choice(['관계기업', '공동기업']), ccy='KRW', tax=0, share=q, holder='P', acq=acq))
        subs = [c for c in self.cos if c['kind'] == '종속']
        krw = [c for c in subs if c['ccy'] == 'KRW']
        self.multi = False
        if multi_on and len(krw) >= 2:
            # 마지막 원화 종속기업을 첫 원화 종속기업이 보유(같은 취득일)
            top, low = krw[0], krw[-1]
            low['holder'] = top['code']
            low['acq'] = top['acq']
            self.multi = True
        self.subs = subs
        self.assocs = [c for c in self.cos if c['kind'] in ('관계기업', '공동기업')]
        self.byc = {c['code']: c for c in self.cos}
        # 환율(통화별): 0 = 1차연도 기초, y = 연도말. 평균
        self.rate = {}
        for ccy in ccys:
            c0 = RATE0[ccy] + r.randint(-60, 60)
            seq = [c0]
            avg = [None]
            for y in range(self.n_years):
                c1 = seq[-1] + r.randint(-120, 150)
                a_ = int(round((seq[-1] + c1) / 2)) + r.randint(-10, 10)
                avg.append(min(max(a_, min(seq[-1], c1)), max(seq[-1], c1)))      # 평균환율은 기초·기말 사이(V32 범위 점검)
                seq.append(c1)
            self.rate[ccy] = dict(close=seq, avg=avg, mid=int(round((seq[0] + seq[1]) / 2)))
        # 기능
        self.ppa_on = self.on('ppa', 0.55)
        self.oci_on = self.on('oci', 0.3)
        self.outside_on = self.on('outside', 0.25)
        self.bargain_on = self.on('bargain', 0.08)
        no_ic = bool(F.get('no_ic'))
        self.ic_inv = self.on('ic_inv', 0.6) and not no_ic
        self.ic_bal = self.on('ic_bal', 0.5) and not no_ic
        self.ic_loan = self.on('ic_loan', 0.3) and not no_ic
        self.ic_ppe = self.on('ic_ppe', 0.3) and not no_ic
        self.div_on = self.on('div', 0.6) and not no_ic
        self.events_on = self.on('events', 0.3) and not F.get('full_own')

    def frate(self, ccy, y, kind):
        """y: 1.. 연도, kind close/avg. 원화 1."""
        if ccy == 'KRW':
            return 1
        return self.rate[ccy][kind][y]

    def acq_rate(self, c):
        if c['ccy'] == 'KRW':
            return 1
        R = self.rate[c['ccy']]
        return R['close'][0] if c['acq'].month == 1 else R['mid']

    # ------------------------------------------------------------------ 원장 시뮬레이션
    def opening(self, c, size):
        """시작일 재무상태(기능통화). 반환 Book."""
        r = self.r
        b = Book(c['code'], c['ccy'], c['tax'])
        ccy = c['ccy']
        cash = self.amt(ccy, size * r.uniform(0.15, 0.3))
        ar = self.amt(ccy, size * r.uniform(0.1, 0.2))
        inv = self.amt(ccy, size * r.uniform(0.1, 0.2))
        ppe = self.amt(ccy, size * r.uniform(0.3, 0.6))
        # 지배기업도 공정가치 금융자산(OCI)을 둘 수 있다. 첫 기간 기초 OCI 누계는 개시자본 행으로 넘긴다
        fa = self.amt(ccy, size * r.uniform(0.05, 0.1)) if (self.oci_on and r.random() < 0.6) else 0
        ap = self.amt(ccy, size * r.uniform(0.05, 0.15))
        bor = self.amt(ccy, size * r.uniform(0.05, 0.25))
        cap = self.amt(ccy, size * r.uniform(0.2, 0.4))
        oci = self.amt(ccy, size * r.uniform(0.0, 0.02)) if fa else 0
        assets = cash + ar + inv + ppe + fa
        re_ = assets - ap - bor - cap - oci
        lines = {'현금': cash, '매출채권': ar, '재고자산': inv, '유형자산': ppe, '매입채무': -ap, '차입금': -bor, '자본금': -cap,
                 '이익잉여금': -re_}
        if fa:
            lines['공정가치금융자산'] = fa
            lines['금융자산평가이익'] = -oci
        b.post(lines)
        b.cash0 = cash
        b.has_fa = bool(fa)
        return b

    def run(self):
        r = self.r
        self.build()
        F = self.force
        Y = self.n_years
        self.books = {}
        size = {}
        for c in self.cos:
            if c['kind'] in ('관계기업', '공동기업'):
                continue
            size[c['code']] = r.uniform(3000, 8000) if c['code'] == 'P' else r.uniform(500, 2500)
            self.books[c['code']] = self.opening(c, size[c['code']])
            if c['code'] == 'P':
                # 지배기업 자금: 취득대가 지급용 차입
                self.books['P'].post({'현금': self.amt('KRW', size['P'] * 0.8), '차입금': -self.amt('KRW', size['P'] * 0.8)})
                self.books['P'].cash0 = self.books['P'].g('현금')
        # 취득일 자본, PPA, 취득대가
        self.acq_eq, self.ppa, self.cost = {}, {}, {}
        for c in self.subs:
            b = self.books[c['code']]
            eq = {a: -b.g(a) for a in ('자본금', '이익잉여금', '금융자산평가이익') if b.g(a)}
            self.acq_eq[c['code']] = eq
            na = sum(eq.values())
            items = []
            if self.ppa_on and r.random() < 0.7:
                if r.random() < 0.6:
                    items.append(('토지', '유형자산', self.u(c['ccy'], 20, 150), '비상각', None, None, None))
                if r.random() < 0.7 or not items:
                    items.append(('건물', '유형자산', self.u(c['ccy'], 20, 200), '상각', r.choice([60, 120, 180, 240]), '유형자산', '감가상각비'))
            self.ppa[c['code']] = items
            fvd = sum(x[2] for x in items)
            dtl = sum(x[2] * c['tax'] for x in items)
            na_fv = na + fvd - dtl
            p = c['share']
            prem = r.uniform(-0.08, -0.02) if self.bargain_on and r.random() < 0.5 else r.uniform(0.02, 0.35)
            cost_fc = p * na_fv * (1 + prem)
            q = 1000 if c['ccy'] == 'KRW' else 100
            cost_fc = int(round(cost_fc / q)) * q
            self.cost[c['code']] = cost_fc * self.acq_rate(c)       # 보유회사 통화(지배기업 또는 원화 중간지배기업) = 원화
        for c in self.assocs:
            na0 = self.amt('KRW', r.uniform(300, 1500))
            self.acq_eq[c['code']] = {'자본금': na0}
            cost = int(round(c['share'] * na0 * (1 + r.uniform(0.0, 0.3)) / 1000)) * 1000
            self.cost[c['code']] = cost
            c['na'] = na0
        # 취득대가 지급(취득일, 보유회사 장부)
        for c in self.subs + self.assocs:
            h = self.books[c['holder']]
            acct = '종속기업투자' if c['kind'] == '종속' else '관계기업투자'
            h.post({acct: self.cost[c['code']], '현금': -self.cost[c['code']]})
            tag = '종속취득대가' if c['kind'] == '종속' else ''
            item = '종속기업투자의 취득' if c['kind'] == '종속' else '관계기업투자의 취득'
            h.cf.append(('투자', '투자', item, -self.cost[c['code']], tag, c['code'] if tag else ''))
        # 지분변동 이벤트 계획
        self.events = []
        self.inv_book = {c['code']: self.cost[c['code']] for c in self.subs}
        self.cur_share = {c['code']: c['share'] for c in self.subs}
        if self.events_on:     # 소유관계 시트가 있어도 지배기업 직접 보유 종속기업(중간지배기업 제외)은 지분변동 대상
            cands = [c for c in self.subs if c['holder'] == 'P' and not (self.multi and c['code'] == self._top())]
            if cands:
                c = cands[r.randrange(len(cands))]
                y = r.randint(1, Y)
                typ = r.choice(['추가취득', '일부처분', '유상증자'] if c['ccy'] == 'KRW' else ['추가취득', '일부처분'])
                p0 = c['share']
                if typ == '일부처분' and p0 - 0.1 < 0.51:
                    typ = '추가취득'
                if typ in ('추가취득', '유상증자') and p0 >= 0.96:
                    typ = '일부처분'
                if typ == '일부처분':
                    p1 = round(p0 - r.choice([0.05, 0.1]), 2)
                else:
                    p1 = round(min(1.0, p0 + r.choice([0.05, 0.1])), 2)
                date = D(self.Y1 + y - 1, 10, 1) if (y == 1 and c['acq'].month == 7) else D(self.Y1 + y - 1, r.choice([4, 7, 10]), 1)
                self.events.append(dict(s=c['code'], y=y, date=date, type=typ, p0=p0, p1=p1))
        # 연도별
        self.ic_rows = {k: [] for k in ('채권채무', '수익비용', '미실현_재고', '미실현_유형자산', '배당', 'CF내부거래')}
        self.assoc_rows = []
        self.loans = []
        sub_krw = [c for c in self.subs if c['ccy'] == 'KRW']
        if self.ic_loan and sub_krw:
            s = sub_krw[r.randrange(len(sub_krw))]
            self.loans.append(dict(lender='P', borrower=s['code'], y=r.randint(1, Y), amt=self.amt('KRW', r.uniform(20, 150)),
                                   rate=r.choice([0.03, 0.05])))
        else:
            r.randrange(1)
        ppe_tx = None
        if self.ic_ppe:
            ents = ['P'] + [c['code'] for c in sub_krw]
            if len(ents) >= 2:
                a, bb = r.sample(ents, 2)
                yy = r.randint(1, Y)
                ppe_tx = dict(seller=a, buyer=bb, y=yy, date=D(self.Y1 + yy - 1, 10, 1),
                              price=self.amt('KRW', r.uniform(30, 120)), gain_pct=r.uniform(-0.1, 0.4), life=r.choice([0, 36, 60, 120]))
        self.ppe_tx = ppe_tx
        for y in range(1, Y + 1):
            self.year(y)
        return self

    def _top(self):
        return next(c['code'] for c in self.subs if c['holder'] == 'P' and any(x['holder'] == c['code'] for x in self.subs))

    def year(self, y):
        r = self.r
        fy0, fy1 = D(self.Y1 + y - 1, 1, 1), D(self.Y1 + y - 1, 12, 31)
        B = self.books
        for code, b in B.items():
            b.adj = {}
            if y > 1:
                b.cf = []
                b.cash0 = b.g('현금')
        frac = {}
        for code in B:
            c = self.byc[code]
            frac[code] = 0.5 if (y == 1 and c.get('acq') and c['acq'].month == 7) else 1.0
        # 1) 외부 매출, 매출원가 비율
        sales = {}
        for code, b in B.items():
            s = self.u(b.ccy, 300, 1200) * frac[code] if code != 'P' else self.u('KRW', 2000, 5000)
            s = int(s // 1000 * 1000) if b.ccy == 'KRW' else int(s // 100 * 100)
            b.post({'매출채권': s, '매출': -s})
            sales[code] = s
        cogs_ratio = {code: r.uniform(0.55, 0.75) for code in B}
        # 2) 내부 매출(재고)
        ic_sales = []
        if self.ic_inv:
            ents = [c for c in self.cos if c['code'] in B]
            npairs = r.randint(1, 3)
            for _ in range(npairs):
                a, bb = r.sample(ents, 2)
                if a['ccy'] != 'KRW' and bb['ccy'] != 'KRW':
                    continue
                if a['ccy'] != 'KRW' or bb['ccy'] != 'KRW':
                    fx = a['ccy'] if a['ccy'] != 'KRW' else bb['ccy']
                    usd = self.u(fx, 30, 200) // 1000 * 1000 or 1000
                    X = usd * self.frate(fx, y, 'avg')
                    s_fc = usd if a['ccy'] != 'KRW' else X
                    b_fc = usd if bb['ccy'] != 'KRW' else X
                else:
                    X = self.u('KRW', 30, 200)
                    s_fc = b_fc = X
                m = r.choice([0.15, 0.2, 0.25, 0.3])
                keep = r.choice([0, 0.2, 0.3, 0.5])
                ic_sales.append(dict(seller=a['code'], buyer=bb['code'], X=X, s_fc=s_fc, b_fc=b_fc, m=m, keep=keep))
        for t in ic_sales:
            B[t['seller']].post({'매출채권': t['s_fc'], '매출': -t['s_fc']})
            B[t['buyer']].post({'재고자산': t['b_fc'], '매입채무': -t['b_fc']})
        # 3) 매출원가(재고 감소), 외부 매입
        for code, b in B.items():
            ext = sales[code]
            cogs = int(ext * cogs_ratio[code]) + sum(int(t['s_fc'] * (1 - t['m'])) for t in ic_sales if t['seller'] == code)
            q = 1000 if b.ccy == 'KRW' else 100
            cogs = cogs // q * q
            ic_keep = sum(int(t['b_fc'] * t['keep']) // q * q for t in ic_sales if t['buyer'] == code)
            inv_target = max(self.amt(b.ccy, r.uniform(50, 300)), ic_keep)
            buy = max(0, cogs + inv_target - b.g('재고자산'))
            b.post({'재고자산': buy, '매입채무': -buy})
            b.post({'매출원가': cogs, '재고자산': -cogs})
        # 4) 판관비, 감가상각, 설비투자, 차입, 이자
        dep_of = {}
        for code, b in B.items():
            sga = self.u(b.ccy, 30, 150) if code != 'P' else self.u('KRW', 200, 600)
            sga = int(sga * frac[code]) // 1000 * 1000 if b.ccy == 'KRW' else int(sga * frac[code]) // 100 * 100
            b.post({'판매관리비': sga, '현금': -sga})
            q = 1000 if b.ccy == 'KRW' else 100
            dep = int(b.g('유형자산') * 0.1 * frac[code]) // q * q
            b.post({'감가상각비': dep, '유형자산': -dep})
            dep_of[code] = dep
            capex = self.u(b.ccy, 10, 120)
            b.post({'유형자산': capex, '현금': -capex})
            b.cf.append(('투자', '투자', '유형자산의 취득', -capex, '', ''))
            dbor = self.u(b.ccy, -60, 100)
            if dbor < 0:
                dbor = max(dbor, b.g('차입금'))      # 상환은 잔액 한도(차입금은 대변 음수)
            b.post({'현금': dbor, '차입금': -dbor})
            if dbor:
                b.cf.append(('재무', '재무', '차입금의 증가(감소)', dbor, '', ''))
            intr = int(-b.g('차입금') * 0.04 * frac[code])
            intr = intr // 1000 * 1000 if b.ccy == 'KRW' else intr // 100 * 100
            if intr:
                b.post({'이자비용': intr, '현금': -intr})
        # 5) 내부 대여금(원화 P 가 원화 종속에 대여), 이자
        for ln in self.loans:
            if ln['y'] == y:
                L = ln['amt']
                B['P'].post({'단기대여금': L, '현금': -L})
                B['P'].cf.append(('투자', '투자', '대여금의 증가', -L, '', ''))
                B[ln['borrower']].post({'현금': L, '차입금': -L})
                B[ln['borrower']].cf.append(('재무', '재무', '차입금의 증가(감소)', L, '', ''))
                self.ic_rows['CF내부거래'] += [[y, 'P', '투자', '대여금의 증가', -L, '내부 대여'],
                                            [y, ln['borrower'], '재무', '차입금의 증가(감소)', L, '내부 차입']]
            if ln['y'] <= y:
                L = ln['amt']
                i = int(L * ln['rate']) // 1000 * 1000
                B['P'].post({'현금': i, '이자수익': -i})
                B[ln['borrower']].post({'이자비용': i, '현금': -i})
                self.ic_rows['채권채무'].append([y, 'P', '단기대여금', L, ln['borrower'], '차입금', L, '내부 대여금'])
                self.ic_rows['수익비용'].append([y, 'P', '이자수익', i, ln['borrower'], '이자비용', i, '대여금 이자'])
        # 6) 내부 유형자산 매각(원화 회사 간)
        t = self.ppe_tx
        if t and t['y'] == y:
            sb, bb = B[t['seller']], B[t['buyer']]
            price = t['price']
            bv = int(price / (1 + t['gain_pct'])) // 1000 * 1000
            bv = min(bv, sb.g('유형자산'))
            gain = price - bv
            sb.post({'현금': price, '유형자산': -bv, '유형자산처분이익': -gain})
            sb.cf.append(('투자', '투자', '유형자산의 처분', price, '', ''))
            sb.adj['유형자산처분이익'] = sb.adj.get('유형자산처분이익', 0) - gain
            bb.post({'유형자산': price, '현금': -price})
            bb.cf.append(('투자', '투자', '유형자산의 취득', -price, '', ''))
            self.ic_rows['CF내부거래'] += [[y, t['buyer'], '투자', '유형자산의 취득', -price, '내부 설비 매입'],
                                        [y, t['seller'], '투자', '유형자산의 처분', price, '내부 설비 매각']]
            self.ic_rows['미실현_유형자산'].append([f'T{y}', t['date'].isoformat(), t['seller'], t['buyer'], price, bv, t['life'],
                                               '유형자산', '유형자산' if t['life'] else None, '감가상각비' if t['life'] else None,
                                               '유형자산처분이익', '내부 설비 매각', None])
            t['bv'] = bv
        if t and t['y'] <= y and t['life']:
            # 매입회사 감가상각(월할, 거래일 다음 달부터 15일 기준: 10월 1일 거래는 당해 3개월)
            months = 3 if t['y'] == y else 12
            dd = int(t['price'] * months / t['life'])
            B[t['buyer']].post({'감가상각비': dd, '유형자산': -dd})
            dep_of[t['buyer']] += dd
        # 7) 지분변동 이벤트(지배기업 장부, 종속기업 자본)
        ev_cash = {}
        for e in self.events:
            if e['y'] != y:
                continue
            s = e['s']
            c = self.byc[s]
            p0, p1 = e['p0'], e['p1']
            if e['type'] == '추가취득':
                na_fc = -sum(B[s].g(a) for a in ('자본금', '이익잉여금', '금융자산평가이익'))
                C = int((p1 - p0) * na_fc * self.frate(c['ccy'], y, 'avg') * r.uniform(0.9, 1.3)) // 1000 * 1000
                B['P'].post({'종속기업투자': C, '현금': -C})
                B['P'].cf.append(('투자', '투자', '종속기업투자의 추가 취득', -C, '지분거래', s))
                e.update(C=C, K=0, dinv=C, gain_acct=None)
                self.inv_book[s] += C
            elif e['type'] == '일부처분':
                na_fc = -sum(B[s].g(a) for a in ('자본금', '이익잉여금', '금융자산평가이익'))
                C = int((p0 - p1) * na_fc * self.frate(c['ccy'], y, 'avg') * r.uniform(0.8, 1.4)) // 1000 * 1000
                dinv = -int(round(self.inv_book[s] * (p0 - p1) / p0))
                gain = C + dinv
                B['P'].post({'현금': C, '종속기업투자': dinv, '종속기업투자처분이익': -gain})
                B['P'].cf.append(('투자', '투자', '종속기업투자의 일부 처분', C, '지분거래', s))
                B['P'].adj['종속기업투자처분이익'] = B['P'].adj.get('종속기업투자처분이익', 0) - gain
                e.update(C=C, K=0, dinv=dinv, gain_acct='종속기업투자처분이익')
                self.inv_book[s] += dinv
            else:   # 유상증자: 지배기업이 신주 전부 인수(원화)
                K = self.amt('KRW', r.uniform(30, 150))
                B[s].post({'현금': K, '자본금': -K})
                B[s].cf.append(('재무', '재무', '유상증자', K, '지분거래', ''))
                B['P'].post({'종속기업투자': K, '현금': -K})
                B['P'].cf.append(('투자', '투자', '종속기업 유상증자 참여', -K, '지분거래', s))
                e.update(C=K, K=K, dinv=K, gain_acct=None)
                self.inv_book[s] += K
            self.cur_share[s] = p1
        # 8) 공정가치 금융자산 평가(OCI)
        for code, b in B.items():
            if getattr(b, 'has_fa', False):
                v = self.u(b.ccy, -15, 25)
                b.post({'공정가치금융자산': v, '금융자산평가이익': -v})
        # 9) 관계기업: 순이익, 배당(보유회사 수취)
        for c in self.assocs:
            code = c['code']
            f = 0.5 if (y == 1 and c['acq'].month == 7) else 1.0
            ni = int(self.amt('KRW', r.uniform(-40, 160)) * f) // 1000 * 1000
            dv = (self.amt('KRW', r.uniform(0, 40)) // 100000 * 100000) if (self.div_on or True) and r.random() < 0.6 else 0
            rec = int(round(c['share'] * dv))
            if rec:
                B[c['holder']].post({'현금': rec, '배당금수익': -rec})
                self._divin(B[c['holder']], rec)
                self.ic_rows['배당'].append([y, code, c['holder'], dv, rec, '배당금수익', '관계기업 배당'])
            c['na'] = c['na'] + ni - dv
            self.assoc_rows.append([code, y, c['na'], ni, None, None, None, None, None, None, None, None, None, None, None, None,
                                    None, None, None, None, None, ''])
        # 10) 법인세(현금), 배당(하위부터)
        order = sorted(B, key=lambda x: (0 if self._is_low(x) else 1 if x != 'P' else 2))
        for code in order:
            b = B[code]
            c = self.byc[code]
            pre = -sum(b.g(a) for a in ACC if ACC[a][1] in (REV, EXP))
            pre_ex = pre - b.pl('배당금수익')
            tax = int(max(pre_ex, 0) * b.tax)
            tax = tax // 1000 * 1000 if b.ccy == 'KRW' else tax // 100 * 100
            if tax:
                b.post({'법인세비용': tax, '현금': -tax})
            if code == 'P':
                dp = self.amt('KRW', r.uniform(0, 200)) // 1000000 * 1000000 if r.random() < 0.7 else 0
                if dp:
                    b.post({'이익잉여금': dp, '현금': -dp})
                    b.cf.append(('재무', '재무', '배당금의 지급', -dp, '', ''))
                    self.ic_rows['배당'].append([y, 'P', '외부', dp, 0, '', '지배기업 주주 배당'])
                continue
            if not self.div_on or r.random() < 0.3:
                continue
            q = 1000 if b.ccy == 'KRW' else 100
            dv = self.amt(b.ccy, r.uniform(10, 80)) // q * q
            if b.ccy != 'KRW':
                dv = dv // 100 * 100
            b.post({'이익잉여금': dv, '현금': -dv})
            b.cf.append(('재무', '재무', '배당금의 지급', -dv, '', ''))
            holder = c['holder']
            p = self.cur_share.get(code, c['share'])
            d_pres = dv * self.frate(c['ccy'], y, 'avg')
            rec = int(round(p * d_pres))
            hb = B[holder]
            hb.post({'현금': rec, '배당금수익': -rec})
            self._divin(hb, rec)
            self.ic_rows['배당'].append([y, code, holder, d_pres, rec, '배당금수익', ''])
        # 11) 운전자본: 매출채권 회수, 매입채무 지급(내부 잔액은 원화 쌍만)
        ic_bal = {}
        if self.ic_bal:
            for t in ic_sales:
                if self.byc[t['seller']]['ccy'] == 'KRW' and self.byc[t['buyer']]['ccy'] == 'KRW' and r.random() < 0.7:
                    v = int(t['X'] * r.choice([0.2, 0.4, 0.5])) // 1000 * 1000
                    if v:
                        ic_bal[(t['seller'], t['buyer'])] = ic_bal.get((t['seller'], t['buyer']), 0) + v
        for code, b in B.items():
            q = 1000 if b.ccy == 'KRW' else 100
            ar_ic = sum(v for (s_, _), v in ic_bal.items() if s_ == code)
            ap_ic = sum(v for (_, b_), v in ic_bal.items() if b_ == code)
            ar_t = max(ar_ic, int(b.g('매출') * -r.uniform(0.1, 0.25)) // q * q)
            ap_t = max(ap_ic, int(b.g('매출원가') * r.uniform(0.08, 0.2)) // q * q)
            b.post({'현금': b.g('매출채권') - ar_t, '매출채권': ar_t - b.g('매출채권')})
            b.post({'현금': ap_t + b.g('매입채무'), '매입채무': -ap_t - b.g('매입채무')})
        for (s_, b_), v in ic_bal.items():
            self.ic_rows['채권채무'].append([y, s_, '매출채권', v, b_, '매입채무', v, '내부 상품 외상'])
        # 내부거래 손익, 미실현 재고 행
        agg = {}
        for t in ic_sales:
            key = (t['seller'], t['buyer'])
            a = agg.setdefault(key, dict(X=0, keep=0, m=t['m'], b_fc=0))
            a['X'] += t['X']
            q = 1000 if self.byc[t['buyer']]['ccy'] == 'KRW' else 100
            kfc = int(t['b_fc'] * t['keep']) // q * q
            a['keep'] += kfc * self.frate(self.byc[t['buyer']]['ccy'], y, 'close')
        for (s_, b_), a in agg.items():
            self.ic_rows['수익비용'].append([y, s_, '매출', a['X'], b_, '매출원가', a['X'], '내부 상품 매출'])
            if a['keep']:
                self.ic_rows['미실현_재고'].append([y, s_, b_, a['keep'], a['m'], '재고자산', '매출원가', None, ''])
        # 12) CF(간접법) 마감과 기말 스냅숏
        for code, b in B.items():
            self.close_year(b, y, dep_of[code])

    def _is_low(self, code):
        c = self.byc[code]
        return c.get('holder') not in (None, 'P')

    def _divin(self, b, rec):
        b.adj['배당금수익'] = b.adj.get('배당금수익', 0) - rec
        b.cf.append(('영업', '배당금수취', '배당금의 수취', rec, '', ''))

    def close_year(self, b, y, dep):
        ni = -sum(b.g(a) for a in ACC if ACC[a][1] in (REV, EXP))
        prev = b.wc.get(y - 1, b.open_wc)
        lines = [('기초현금', '', '기초현금', b.cash0, '', ''), ('영업', '당기순이익', '당기순이익', ni, '당기순이익', '')]
        if dep:
            lines.append(('영업', '조정', '감가상각비', dep, '', ''))
        for a, v in b.adj.items():
            if v:
                lines.append(('영업', '조정', a, v, '', ''))
        for a, item, sg in (('매출채권', '매출채권의 감소(증가)', -1), ('재고자산', '재고자산의 감소(증가)', -1), ('매입채무', '매입채무의 증가(감소)', 1)):
            v = -(b.g(a) - prev[a])          # 차변 + 기준: 자산 증가·부채 감소 = 현금 감소
            if v:
                lines.append(('영업', '자산부채변동', item, v, '', ''))
        lines += [x for x in b.cf]
        flows = sum(x[3] for x in lines if x[0] != '기초현금')
        assert flows == b.g('현금') - b.cash0, (b.code, y, flows, b.g('현금') - b.cash0, lines)
        b.cfs[y] = lines
        b.wc[y] = {a: b.g(a) for a in ('매출채권', '재고자산', '매입채무')}
        b.snap_norm[y] = {a: SIGN[ACC[a][1]] * v for a, v in b.bal.items()}
        # 마감: 손익을 이익잉여금으로
        pl = {a: -v for a, v in b.bal.items() if ACC[a][1] in (REV, EXP) and v}
        pl['이익잉여금'] = -sum(pl.values())
        b.post(pl)

    # ------------------------------------------------------------------ spec
    def spec(self):
        Y = self.n_years
        st = {'연결실체명': 'P 연결(G4 합성)', '지배기업 회사코드': 'P', '이익잉여금 계정': '이익잉여금', '잔액 기준(마감전/마감후)': '마감전'}
        for i, d in enumerate(self.dates, 1):
            st[f'기준일{i}'] = d.isoformat()
        if self.kgaap:
            st[GAAP_KEY] = '일반기업회계기준'
        cos = []
        for c in self.cos:
            if c['kind'] == '지배':
                cos.append(['P', 'P', '지배', 'KRW', c['tax'], 1, None, None, None, None, None, None, None, None, 'N', None, None, '',
                            None, None, None])
                continue
            sub = c['kind'] == '종속'
            ob = 'Y' if (sub and self.outside_on and c['holder'] == 'P' and not self.multi) else 'N'
            life = self.r.choice([5, 10, 20]) if self.kgaap else None
            cos.append([c['code'], c['code'], c['kind'], c['ccy'], c['tax'], c['share'],
                        '종속기업투자' if sub else '관계기업투자', c['acq'].isoformat(),
                        self.cost[c['code']] if c['ccy'] == 'KRW' or not sub else self.cost[c['code']],
                        self.acq_rate(c) if c['ccy'] != 'KRW' else None, None, None, None, None, ob, None, None, '',
                        None, life, '원가' if self.kgaap else None])
        acq = []
        for c in self.subs + self.assocs:
            for a, v in self.acq_eq[c['code']].items():
                acq.append([c['code'], a, v, ''])
        bal = []
        for code, b in self.books.items():
            accts = sorted({a for y in b.snap_norm for a in b.snap_norm[y]}, key=list(ACC).index)
            for a in accts:
                vals = [b.snap_norm[y].get(a, 0) for y in range(1, Y + 1)]
                bal.append([code, a, ACC[a][0], ACC[a][1]] + vals)
        cf = []
        for code, b in self.books.items():
            for y in range(1, Y + 1):
                for act, grp, item, v, tag, tgt in b.cfs[y]:
                    cf.append([code, y, act, grp, item, v, tag, tgt])
        spec = {'설정': st, '회사': cos, '취득시 자본': acq, '공시계정': [list(x) for x in DISC], '잔액': bal, 'CF': cf}
        for k, rows in self.ic_rows.items():
            if rows:
                spec[k] = rows
        ppa = []
        for s, items in self.ppa.items():
            for it, a, v, kind, life, accum, exp in items:
                ppa.append([s, it, a, v, kind, life, accum, exp, None])
        if ppa:
            spec['PPA'] = ppa
        rates = []
        used = {c['ccy'] for c in self.subs if c['ccy'] != 'KRW'}
        for ccy in sorted(used):
            for y in range(1, Y + 1):
                rates.append([ccy, y, self.rate[ccy]['close'][y], self.rate[ccy]['avg'][y], None])
        if rates:
            spec['환율'] = rates
        pb = self.books['P']
        oe = [[1, '자본금', -pb.open_eq['자본금']], [1, '이익잉여금', -pb.open_eq['이익잉여금']], [1, '비지배지분', 0]]
        if pb.open_eq.get('금융자산평가이익'):
            oe.append([1, '금융자산평가손익누계', -pb.open_eq['금융자산평가이익']])
        spec['개시자본'] = oe
        if self.events:
            spec['지분변동'] = [[e['s'], e['date'].isoformat(), e['type'], e['p0'], e['p1'], e['C'], 'Y', e['K'], None, None, e['dinv'],
                              e['gain_acct'], 'G4 합성'] + [None] * 20 + [0 if e['type'] == '유상증자' else None]
                             for e in self.events]   # 34번째 칸 신주발행비 총액: 합성 증자는 발행비 없음(0, 공란이면 REVIEW)
        if self.assoc_rows:
            spec['관계기업'] = self.assoc_rows
        if self.multi:
            own = []
            for c in self.subs:
                own.append([c['holder'], c['code'], c['share'], c['acq'].isoformat()])
            spec['소유관계'] = own
        self._extras(spec)
        return spec

    def on2(self, feat, p):
        x = self.r2.random() < p
        fs = self.force.get('features') or {}
        return bool(fs[feat]) if feat in fs else x

    def _extras(self, spec):
        """우선주(U19)와 이전대가 구성·조건부대가·취득관련원가(U15). 지배기업 직접 보유 원화 종속기업, 지분변동·다단계 밖."""
        r = self.r2
        Y = self.n_years
        ev = {e['s'] for e in self.events}
        cands = [c for c in self.subs if c['ccy'] == 'KRW' and c['holder'] == 'P' and c['code'] not in ev and not self.multi]
        self.pref_s = self.cc_s = None
        pref_on = self.on2('pref', 0.3) and not self.force.get('full_own')
        cc_on = self.on2('cc', 0.3) and not self.outside_on
        if pref_on and cands:
            c = cands[r.randrange(len(cands))]
            s = c['code']
            cap = self.acq_eq[s].get('자본금', 0)
            par = int(round(cap * r.uniform(0.2, 0.4) / 1000)) * 1000
            if par > 0:
                cum = r.random() < 0.6
                part = r.random() < 0.3
                rate = r.choice([0.03, 0.05, 0.08])
                meas = int(round(par * r.uniform(0.9, 1.2) / 1000)) * 1000
                spec['우선주'] = [[s, '우선주', '우선주', '누적' if cum else '비누적', '참가' if part else '비참가', None, 'N', rate, par, None,
                                cap - par, None, 0, None, None, meas, 'N', None, 'G4 합성']]
                per = []
                for y in range(1, Y + 1):
                    if not cum and r.random() < 0.5:
                        per.append([s, y, int(round(rate * par)), 0, 0, None, ''])
                if per:
                    spec['우선주기간'] = per
                self.pref_s = s
        if cc_on and cands:
            c = cands[r.randrange(len(cands))]
            s = c['code']
            cost = self.cost[s]
            ccv = int(round(cost * r.uniform(0.05, 0.15) / 1000)) * 1000
            ac = int(round(cost * r.uniform(0.005, 0.03) / 1000)) * 1000
            if ccv > 0:
                spec['취득대가'] = [[s, '현금', cost - ccv, None, None, None, ''], [s, '조건부대가', ccv, '부채', '조건부대가부채', None, '']]
                if ac:
                    spec['취득대가'].append([s, '취득관련원가', ac, None, None, None, ''])
                spec['조건부대가'] = [[s, y, int(round(ccv * r.uniform(0.7, 1.3) / 1000)) * 1000, ccv, ''] for y in range(1, Y + 1)]
                for row in spec['잔액']:
                    if row[0] == 'P' and row[1] == '현금':
                        row[4:] = [v + ccv - ac for v in row[4:]]
                    elif row[0] == 'P' and row[1] == '종속기업투자':
                        row[4:] = [v + ac for v in row[4:]]
                spec['잔액'].append(['P', '조건부대가부채', '기타부채', LIAB] + [ccv] * Y)
                for row in spec['CF']:
                    if row[0] == 'P' and row[1] == 1 and row[6] == '종속취득대가' and row[7] == s:
                        row[5] += ccv - ac
                    elif row[0] == 'P' and row[1] >= 2 and row[2] == '기초현금':
                        row[5] += ccv - ac
                spec['공시계정'] = spec['공시계정'] + [['기타부채', '비유동부채', 18, ''], ['기타비용', '기타비용', 28, '']]
                self.cc_s = s

    def meta(self):
        return dict(seed=self.seed, years=self.n_years, kgaap=self.kgaap, cos=[(c['code'], c['kind'], c['ccy'], c['share'], c.get('holder'))
                                                                             for c in self.cos],
                    features=dict(foreign=any(c['ccy'] != 'KRW' for c in self.subs), ppa=any(self.ppa.values()), ic_inv=self.ic_inv,
                                  ic_bal=self.ic_bal, ic_loan=bool(self.loans), ic_ppe=bool(self.ppe_tx), div=self.div_on,
                                  events=bool(self.events), multi=self.multi, assoc=bool(self.assocs), oci=self.oci_on,
                                  outside=self.outside_on, kgaap=self.kgaap, bargain=self.bargain_on,
                                  **({'pref': True} if getattr(self, 'pref_s', None) else {}), **({'cc': True} if getattr(self, 'cc_s', None) else {})),
                    force={k: v for k, v in self.force.items()})


def _patch_open(g):
    """원장 시작 시점 자본(개시자본용)을 기록하도록 opening 을 감싼다."""
    orig = g.opening

    def opening(c, size):
        b = orig(c, size)
        b.open_eq = {a: b.g(a) for a in ('자본금', '이익잉여금', '금융자산평가이익')}
        b.open_wc = {a: b.g(a) for a in ('매출채권', '재고자산', '매입채무')}
        return b
    g.opening = opening
    return g


def gen(seed, force=None):
    """반환 (spec, meta)."""
    g = _patch_open(Gen(seed, force))
    g.run()
    return g.spec(), g.meta()


# ------------------------------------------------------------------ 변형
def shuffle(spec, seed):
    """행 순서 섞기(모든 목록 시트). 설정·정책 제외."""
    r = random.Random(seed * 7919 + 1)
    out = {}
    for k, v in spec.items():
        if isinstance(v, list) and k not in ('정책',):
            v = [list(x) for x in v]
            r.shuffle(v)
        out[k] = v
    return out


def scale(spec, k):
    """금액 칸 전부 k 배(지분율·환율·비율 제외)."""
    out = json.loads(json.dumps(spec))
    for sh, cols in MONEY.items():
        for row in out.get(sh) or []:
            for c in cols:
                if c - 1 < len(row) and isinstance(row[c - 1], (int, float)) and not isinstance(row[c - 1], bool):
                    row[c - 1] = row[c - 1] * k
    return out


def single_year(spec, K):
    """마지막 기준일 K(1부터)만 남긴 단년 입력. 이월 JSON 은 호출하는 쪽이 '연결이월' 로 넣는다."""
    out = json.loads(json.dumps(spec))
    st = out['설정']
    d = st[f'기준일{K}']
    for i in range(1, 7):
        st.pop(f'기준일{i}', None)
    st['기준일1'] = d
    out['잔액'] = [r[:4] + [r[3 + K]] for r in out['잔액']]
    for sh, col in KCOL.items():
        if sh not in out:
            continue
        rows = []
        for r in out[sh]:
            if r[col - 1] == K:
                r[col - 1] = 1
                rows.append(r)
        out[sh] = rows
    out.pop('개시자본', None)
    return out


if __name__ == '__main__':
    import os
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import consol_paths
    consol_paths.utf8_console()
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(2)
    force = {}
    if '--force' in sys.argv:
        for x in sys.argv[sys.argv.index('--force') + 1].split(','):
            force[x] = True
    sp, mt = gen(int(sys.argv[1]), force)
    with open(sys.argv[2], 'w', encoding='utf-8') as fh:
        json.dump(dict(meta=mt, spec=sp), fh, ensure_ascii=False, indent=1)
    if '--materialize' in sys.argv:
        import consol_cases
        consol_cases.materialize(sp, sys.argv[sys.argv.index('--materialize') + 1])
    print(json.dumps(mt, ensure_ascii=False))
