# -*- coding: utf-8 -*-
"""4단계: 지분과 연결범위(L30 추가취득·처분, L31 증자·감자·자기주식, L33 신규 출자, L34 청산·지배력 상실, L37 취득일 순자산).

재료
  표준 전표 줄(draft.load_std), 관계사 거래처 사전(party), 계정 범주(accounts), 표준/표_<원천>.json(투자주식 명세·주주명부),
  계정대사.json(계정별 기초·기말), 선택: 입력 폴더 00 회사·지분변동·취득시 자본 시트(이미 있는 행 표시와 신규 여부 판단).

보유회사 쪽(지배기업·중간지배기업 장부)
  투자주식 범주 계정(종속기업투자, 관계기업투자, 출자금 등)과 대상이 연결회사인 금융자산 계정의 전표를 묶어 대상 회사별 변동을 본다.
  대상 회사: 그 줄 거래처가 사전에서 확정 > 적요·보조계정의 회사 이름(낱말 단위) > 거래처 후보 > 같은 전표 다른 줄의 확정 거래처.
  같은 전표의 현금 줄 = 대가, 투자주식처분손익 줄 = 처분손익, 다른 투자 계정 맞변동 = 단계취득(이전 보유지분 대체) 또는 잔여지분 대체.
  전표번호가 없는 원장은 같은 날 줄을 한 묶음으로 보고, 현금은 금액이 맞는 줄만 대가로 본다.
피투자회사 쪽(종속기업 장부)
  자본금·자본잉여금·자본조정(자기주식) 줄이 있는 전표: 바깥 흐름(현금 등) 방향과 자기주식 증감으로 유상증자·유상감자·자기주식취득·
  자기주식처분, 바깥 흐름이 없으면 무상증자·주식배당·무상감자·결손보전·이익소각. 적요 낱말이 방향과 맞으면 적요 유형을 쓴다.
양쪽 맞추기
  피투자회사 자본 변동과 보유회사 투자주식 변동을 대상·방향·일자(기본 60일 안)로 짝짓는다. 짝이 없는 증자는 지배기업 대가 0.
  보유회사의 첫 증가가 신규 취득이면(명세 기초 0, 입력 회사 시트 취득일이 기간 안, 계정 기초 0) 회사 시트 신규 후보로 보낸다.
  감소 뒤 명세 기말 0 이거나 계정이 그 회사 전용이고 기말 0 이면 전액 감소(회사 시트 처분 후보).
지분율 전후
  주주명부(대상 회사 장부) > 투자주식 명세(보유회사 장부)의 기초·기말. 한 회사에 이벤트가 여럿이면 중간 지분율은 여쭙는다.
취득일 순자산(L37)
  신규 종속기업의 취득일 앞뒤 31일 안 시산표 > 기초 잔액(취득일이 기초 31일 안) > 기초 잔액 + 취득일까지 분개 재구성.
  자본 범주 계정의 정상잔액(대변 +), 기중 시산표·재구성이면 취득일까지 손익을 이익잉여금 줄에 더한다(비고에 금액).

scan(work, input_folder=None, window=60) -> Result(rows, company_rows, acq_rows, signs, questions, recon, evidence, info)
"""
import datetime as dt
import glob
import json
import os
import re
import unicodedata
from collections import OrderedDict, defaultdict

from . import draft as D
from .accounts import AccountMap, CATEGORIES
from .common import norm_party, norm_account, parse_date, to_num, josa, co_label, won
from .party import PartyDict

INV, FIN, CASH, RE_CAT = '투자주식', '금융자산', '현금', '이익잉여금'
CAP = ('자본금', '자본잉여금', '자본조정')
GAIN = ('투자주식처분이익', '투자주식처분손실')
WINDOW = 60
PAID = ('유상증자', '유상감자', '자기주식취득', '자기주식처분')
NOOP = ('무상증자', '주식배당', '무상감자', '결손보전', '이익소각')
UP = ('유상증자', '자기주식처분')            # 피투자회사 순자산 증가, 보유회사 투자주식 증가 쪽
TYPE_WORDS = [('결손보전', ('결손보전', '결손금보전')), ('이익소각', ('이익소각',)), ('무상감자', ('무상감자',)), ('무상증자', ('무상증자',)),
              ('주식배당', ('주식배당',)), ('자기주식처분', ('자기주식처분', '자사주처분', '자사주매각', '자기주식매각')),
              ('자기주식취득', ('자기주식취득', '자사주매입', '자기주식매입', '자사주취득')), ('유상감자', ('유상감자', '감자')),
              ('유상증자', ('유상증자', '증자', '신주발행'))]
GAIN_RE = re.compile(r'(투자|종속|관계|공동|지분|주식|출자).*처분(이익|손실|손익)|^처분(이익|손실|손익)$')
LIQ_STRONG = re.compile(r'해산|잔여\s*재산|청산\s*(배당|분배|종결|절차|등기|완료|인|법인)|법인\s*청산|회사\s*청산')
LIQ_WEAK = re.compile(r'청산')
CONTROL_LOSS = re.compile(r'지배력\s*상실')
PARTICLES = ('', '의', '에', '와', '과', '을', '를', '로', '으로', '측', '앞', '주')
WORDS = ('주식', '지분', '출자', '증자', '감자', '투자', '청산', '해산', '매각', '취득', '처분', '양수', '양도', '신주', '유상', '무상', '설립', '에대한',
         '보유', '인수', '납입', '잔여')
NAME_HEAD = re.compile(r'회사명|법인명|종목|피투자|주주명|주주|성명|명칭|상호|투자처|거래처')


def _nfkc(s):
    return unicodedata.normalize('NFKC', str(s or ''))


def _iso(d):
    return d.isoformat() if isinstance(d, (dt.date, dt.datetime)) else (str(d)[:10] if d else None)


def _pct(v):
    n, ok = to_num(v)
    if not ok or v in (None, ''):
        return None
    n = float(n)
    if isinstance(v, str) and '%' in v or n > 1.0 + 1e-9:
        n = n / 100.0
    return round(n, 6)



GENERIC = ('거래', '대체', '지급', '출자', '취득', '주식', '투자', '현금', '입금', '출금', '송금', '이체', '납입', '대금', '기타', '정산', '보통예금',
           '예금', '분개', '신규', '추가', '매입', '매각', '처분', '증자', '감자', '지분', '회수', '결산', '조정', '수정', '계정', '출자금', '투자금',
           '주식대금', '전표', '일반', '미상', '없음', '기초', '기말', '이월', '잔액', '설립', '인수', '양수', '양도', '청산', '분배', '자본', '납입금',
           '가지급금', '가수금', '미수금', '미지급금', '선급금', '선수금', '대여금', '차입금', '보증금', '수익증권', '금융자산', '종속기업투자',
           '관계기업투자', '투자주식', '지분법', '본사', '지점', '관리팀', '재무팀', '회계팀')


def _generic(text):
    t = re.sub(r'[\s()（）㈜]|주식회사', '', _nfkc(text))
    return not t or t in GENERIC or t.isdigit()


def _memo_name(text):
    """적요에서 고유 이름 한 낱말. 일반 낱말(거래, 출자, 대체 등)·숫자·날짜뿐이면 None."""
    if not text:
        return None
    t0 = re.sub(r'[(（]\s*(주|유|사|재)\s*[)）]|㈜|주식회사|\b주\)', ' ', _nfkc(text))
    for tok in re.split(r'[\s,./\[\]:;·-]+', t0):
        tok = tok.strip('()（）')
        base = tok
        for w in sorted(WORDS + GENERIC, key=len, reverse=True):
            if base.endswith(w) and len(base) > len(w):
                base = base[:-len(w)]
                break
        base = re.sub(r'(의|에|와|과|을|를|로|으로|측|앞)$', '', base) if len(base) > 2 else base
        if len(base) >= 2 and not _generic(base) and not re.fullmatch(r'[\d년월일]+', base) and re.search(r'[가-힣A-Za-z]', base):
            return base
    return None


def _vno(key, bare=False):
    """전표 키에서 전표번호 문구. 번호가 없는 묶음(일자 묶음)이면 빈 문자열."""
    k = str(key or '')
    if not k or k.endswith('|일자'):
        return ''
    no = k.split('|')[-1]
    return f'전표 {no}, ' if bare else f'(전표 {no})'

# ---------------------------------------------------------------- 입력 폴더(선택)
def read_input(folder):
    """00 회사·지분변동·취득시 자본 시트(엑셀 또는 사례 JSON). 반환 dict(회사={코드: 행}, 지분변동=[행], 취득시자본=[행])."""
    out = dict(회사=OrderedDict(), 지분변동=[], 취득시자본=[])
    if not folder or not os.path.isdir(folder):
        return out
    sheets = {}
    js = sorted(glob.glob(os.path.join(folder, '00_*.json')))
    if js:
        d = json.load(open(js[0], encoding='utf-8'))
        sheets = {k: d.get(k) or [] for k in ('회사', '지분변동', '취득시 자본')}
    else:
        xs = [p for p in sorted(glob.glob(os.path.join(folder, '00_*.xlsx'))) if not os.path.basename(p).startswith('~$')]
        if xs:
            import openpyxl
            wb = openpyxl.load_workbook(xs[0], read_only=True, data_only=True)
            for sh in ('회사', '지분변동', '취득시 자본'):
                if sh in wb.sheetnames:
                    sheets[sh] = [list(r) for i, r in enumerate(wb[sh].iter_rows(values_only=True)) if i > 0 and r and r[0] not in (None, '')]
            wb.close()
        ev = [p for p in glob.glob(os.path.join(folder, '07_*.xlsx')) if not os.path.basename(p).startswith('~$')]
        if ev:
            import openpyxl
            wb = openpyxl.load_workbook(ev[0], read_only=True, data_only=True)
            if '지분변동' in wb.sheetnames:
                sheets.setdefault('지분변동', [])
                sheets['지분변동'] += [list(r) for i, r in enumerate(wb['지분변동'].iter_rows(values_only=True)) if i > 0 and r and r[0]]
            wb.close()
    for r in sheets.get('회사') or []:
        if r and r[0] not in (None, ''):
            out['회사'][str(r[0]).strip()] = list(r)
    out['지분변동'] = [list(r) for r in sheets.get('지분변동') or [] if r and r[0]]
    out['취득시자본'] = [list(r) for r in sheets.get('취득시 자본') or [] if r and r[0]]
    return out


# ---------------------------------------------------------------- 이름 찾기
class Names:
    """연결회사 이름(공식명, 별칭, 사전에서 확정된 거래처명)을 적요·보조계정 낱말에서 찾는다.
    낱말이 회사 이름과 같거나, 이름 뒤에 조사 또는 지분 관련 낱말(주식, 지분, 출자, 증자 등)만 붙은 경우에만 맞다고 본다.
    '베타정밀서비스'처럼 이름 뒤에 다른 낱말이 붙으면 다른 회사로 본다."""

    def __init__(self, pd):
        idx = defaultdict(set)
        for code, c in pd.companies.items():
            for n in c.get('명칭') or []:
                k = norm_party(n)
                if len(k) >= 2:
                    idx[k].add(code)
        for e in pd.data.get('거래처', []):
            if e.get('판정') == '확정' and e.get('대상회사') and e.get('출처') != ['적요']:
                for n in [e.get('거래처명')] + list(e.get('다른이름') or []):
                    k = norm_party(n)
                    if len(k) >= 2:
                        idx[k].add(e['대상회사'])
        self.idx = {k: next(iter(v)) for k, v in idx.items() if len(v) == 1}
        self.keys = sorted(self.idx, key=len, reverse=True)
        self.ascii = [k for k in self.keys if k.isascii() and len(k) >= 5]

    def find(self, *texts):
        """반환 (회사코드, 맞은 이름) 또는 (None, '')."""
        hits = OrderedDict()
        for text in texts:
            s = _nfkc(text)
            if not s.strip():
                continue
            for part in re.split(r'[\s,./·:;\[\]{}<>]+', s):
                t = norm_party(part)
                if len(t) < 2:
                    continue
                for k in self.keys:
                    if t.startswith(k):
                        rem = t[len(k):]
                        if rem in PARTICLES or any(rem.startswith(w) for w in WORDS):
                            hits.setdefault(self.idx[k], k)
                            break
            whole = norm_party(s)
            for k in self.ascii:
                if k in whole:
                    hits.setdefault(self.idx[k], k)
        if len(hits) == 1:
            return next(iter(hits.items()))
        return None, ''

    def similar(self, name):
        """이름이 연결회사 이름으로 시작하지만 뒤에 다른 낱말이 붙은 경우(비슷한 이름) 그 회사코드. 없으면 None."""
        t = norm_party(name)
        hit = {self.idx[k] for k in self.keys if len(k) >= 3 and t.startswith(k) and t != k}
        return next(iter(hit)) if len(hit) == 1 else None


# ---------------------------------------------------------------- 결과
class Result:
    def __init__(self):
        self.rows, self.company_rows, self.acq_rows, self.signs, self.questions = [], [], [], [], []
        self.recon, self.evidence, self.info = [], [], {}


def _type_from_memo(texts):
    s = re.sub(r'\s+', '', _nfkc(' '.join(t for t in texts if t)))
    for typ, ws in TYPE_WORDS:
        if any(w in s for w in ws):
            return typ
    return None


class Scanner:
    def __init__(self, work, input_folder=None, window=WINDOW):
        P = D.paths(work)
        self.P, self.window = P, window
        if not os.path.exists(P['party']):
            raise FileNotFoundError('거래처 사전이 아직 없습니다. 거래처 사전을 먼저 만들어 주시겠어요?')
        self.pd = PartyDict.load(P['party'])
        self.am = AccountMap.load(P['acct_ov'])
        self.J, self.B = D.load_std(work)
        man = D.jload(P['manifest'], {}) or {}
        self.end = parse_date(man.get('기준일'))
        self.start = parse_date(man.get('시작일'))
        if self.end and not self.start:
            self.start = dt.date(self.end.year, 1, 1)
        self.recon = (D.jload(P['recon'], {}) or {}).get('계정대사', [])
        self.tables = [D.jload(f) for f in sorted(glob.glob(os.path.join(P['std'], '표_*.json')))]
        self.inp = read_input(input_folder)
        self.names = Names(self.pd)
        self.kind = {c: (v.get('구분') or '') for c, v in self.pd.companies.items()}
        for c, r in self.inp['회사'].items():
            if len(r) > 2 and r[2]:
                self.kind[c] = str(r[2]).strip()
        self.parent = next((c for c, k in self.kind.items() if k == '지배'), None)
        # 입력 회사 시트 투자주식 계정(지배 장부)과 지분변동 시트 잔여지분 계정은 이름과 상관없이 투자주식으로 본다
        self.inv_names = {norm_account(r[6]) for r in self.inp['회사'].values() if len(r) > 6 and r[6]}
        self.inv_names |= {norm_account(r[30]) for r in self.inp['지분변동'] if len(r) > 30 and r[30]}
        self._cat = {}
        self.res = Result()
        self.qn = 0

    # ------------------------------------------------------------ 공통
    def cat(self, co, ln_or_code, name=None):
        if name is None:
            code, name = ln_or_code.acct_code, ln_or_code.acct_name
        else:
            code = ln_or_code
        k = (co, code or '', norm_account(name))
        if k not in self._cat:
            cat, why = self.am.category(co, code, name)
            if why != '덮어쓰기':
                if k[2] in self.inv_names and cat not in (INV, FIN):
                    cat = INV
                elif cat not in GAIN and GAIN_RE.search(k[2]) and not re.search(r'유형|무형|고정|설비|토지|건물', k[2]):
                    cat = GAIN[0] if '손실' not in k[2] else GAIN[1]
            self._cat[k] = cat
        return self._cat[k]

    def gubun(self, co, ln):
        return CATEGORIES.get(self.cat(co, ln), ('',))[0]

    def cname(self, code):
        c = self.pd.companies.get(code) or {}
        nm = (c.get('명칭') or [None])[0]
        if not nm and code in self.inp['회사'] and len(self.inp['회사'][code]) > 1:
            nm = self.inp['회사'][code][1]
        return str(nm or code)

    def cq(self, code):
        """문구용 회사 표시: 회사명(코드)."""
        return co_label(code, self.cname(code)) if code else ''

    def ask(self, about, text, rows=None):
        self.qn += 1
        self.res.questions.append(dict(번호=self.qn, 대상=about, 문구=text, 초안=list(rows or [])))

    def sign(self, holder, target, date, what, amount, refs, status='', label=''):
        self.res.signs.append(dict(보유회사=holder, 대상회사=target or '', 이름=label or (self.cname(target) if target else ''), 일자=_iso(date),
                                   내용=what, 금액=amount, 판정=status, 근거=list(refs)[:5]))

    @staticmethod
    def vouchers(co, lines):
        g = OrderedDict()
        for ln in lines:
            k = ln.voucher_key or f'{co}|{_iso(ln.date) or ""}|일자'
            g.setdefault(k, []).append(ln)
        return g

    # ------------------------------------------------------------ 대상 회사
    def target_of(self, co, ln, vl):
        cand = None
        if ln.party_code or ln.party_name:
            t, st = self.pd.resolve_line(ln)
            if st == '확정' and t and t != co:
                return t, '거래처', ln.party_name
            if st == '후보' and t and t != co:
                cand = (t, '후보', ln.party_name)
        t, k = self.names.find(ln.memo, ln.memo2, ln.sub_acct, ln.acct_name)
        if t and t != co:
            if cand and cand[0] == t:
                return cand
            if not cand:
                return t, '적요', k
        if cand:
            return cand
        for o in vl:
            if o is ln or self.cat(co, o) in (INV, FIN):
                continue
            if o.party_code or o.party_name:
                t, st = self.pd.resolve_line(o)
                if st == '확정' and t and t != co:
                    return t, '전표 거래처', o.party_name
        return None, '미상', self.label_of(ln, vl)

    def label_of(self, ln, vl):
        """출자 대상 이름: 그 줄 거래처 > 같은 전표 줄들의 적요·보조계정(일반 낱말을 뺀 고유 이름). 못 찾으면 None."""
        if ln.party_name and not _generic(ln.party_name):
            return str(ln.party_name).strip()
        for o in [ln] + [x for x in vl if x is not ln]:
            nm = _memo_name(o.memo) or _memo_name(o.memo2) or _memo_name(o.sub_acct)
            if nm:
                return nm
        return None

    # ------------------------------------------------------------ 보유회사 쪽
    def holder_events(self):
        out = []
        for co, lines in self.J.items():
            for key, vl in self.vouchers(co, lines).items():
                inv = [ln for ln in vl if self.cat(co, ln) in (INV, FIN)]
                if not inv or all('closing' in ln.flags for ln in vl):
                    continue
                by_date = not vl[0].voucher_key
                groups = OrderedDict()
                for ln in inv:
                    t, how, label = self.target_of(co, ln, vl)
                    if self.cat(co, ln) == FIN and (t is None or how == '후보'):
                        continue
                    g = groups.setdefault((t, how == '후보', label if t is None else ''), dict(lines=[], how=how, label=label))
                    g['lines'].append(ln)
                    if how == '거래처':
                        g['how'] = how
                if not groups:
                    continue
                grouped = {id(ln) for g in groups.values() for ln in g['lines']}
                single = len(groups) == 1
                for (t, _c, _l), g in groups.items():
                    out.append(self._holder_event(co, key, vl, g['lines'], t, g['how'], g['label'], single, by_date, grouped))
        return out

    def _holder_event(self, co, key, vl, gl, t, how, label, single, by_date, grouped):
        net = defaultdict(int)
        names = {}
        for ln in gl:
            k = (ln.acct_code or '', ln.acct_norm)
            net[k] += ln.debit - ln.credit
            names[k] = ln.acct_name
        inc = {k: v for k, v in net.items() if v > 0}
        dec = {k: -v for k, v in net.items() if v < 0}
        kind = self.kind.get(t, '')

        def sublike(k):
            n = names[k]
            if '종속' in n:
                return True
            if any(w in n for w in ('관계', '공동', '지분법', '금융', '증권', '기타포괄', '당기손익', '매도가능')):
                return False
            return kind == '종속'

        other = next((str(o.party_name).strip() for o in vl if o not in gl and o.party_name and not _generic(o.party_name)), '')
        ev = dict(보유회사=co, 대상회사=t, 판단=how, 이름=label, 상대거래처=other, 일자=min(ln.date for ln in gl if ln.date) if any(ln.date for ln in gl) else None,
                  전표=key, 묶음='일자' if by_date else '전표', 근거=[], 계정='', 변동=sum(net.values()), 대체=None, 대체계정='', 대체금액=None,
                  현금=None, 대가=None, 처분손익=None, 처분손익계정='', 비현금=[], 청산=False, 지배력상실적요=False, 쓰임=False, 신규=False)
        reclass = inc and dec and any(sublike(k) for k in inc) != any(sublike(k) for k in dec) if (inc and dec) else False
        if reclass:
            ki = max(inc, key=lambda k: inc[k])
            kd = max(dec, key=lambda k: dec[k])
            if sublike(ki):
                ev.update(대체='단계취득', 계정=names[ki], 변동=inc[ki], 대체계정=names[kd], 대체금액=dec[kd])
            else:
                ev.update(대체='잔여지분', 계정=names[kd], 변동=-dec[kd], 대체계정=names[ki], 대체금액=inc[ki])
        else:
            kmax = max(net, key=lambda k: abs(net[k]))
            ev['계정'] = names[kmax]
        # 대가와 처분손익
        rest = [ln for ln in vl if id(ln) not in grouped]
        cash = [ln for ln in rest if self.cat(co, ln) == CASH]
        gains = [ln for ln in rest if self.cat(co, ln) in GAIN]
        if single or not by_date:
            g = sum(ln.credit - ln.debit for ln in gains) if single else None
            if g is not None and gains:
                ev['처분손익'], ev['처분손익계정'] = g, gains[0].acct_name
        if by_date:
            # 같은 날 다른 거래가 섞일 수 있다: 금액이 맞는 현금 줄만 대가로 본다
            want = None
            if ev['대체'] == '단계취득':
                want = ev['변동'] - ev['대체금액']
            elif ev['대체'] == '잔여지분':
                want = -ev['변동'] - ev['대체금액'] + (ev['처분손익'] or 0)
            elif ev['변동'] > 0:
                want = ev['변동']
            else:
                want = -ev['변동'] + (ev['처분손익'] or 0)
            hit = [ln for ln in cash if abs(ln.debit - ln.credit) == want and want]
            if hit:
                ev['현금'], ev['대가'] = 'Y', want
                cash = hit[:1]
            elif want == 0:
                ev['현금'], ev['대가'] = 'Y', 0
            else:
                ev['대가'] = want
        elif single:
            cnet = sum(ln.debit - ln.credit for ln in cash)
            others = [ln for ln in rest if ln not in cash and ln not in gains]
            onet = sum(ln.debit - ln.credit for ln in others)
            ev['비현금'] = sorted({ln.acct_name for ln in others})
            if ev['변동'] > 0 or ev['대체'] == '단계취득':
                ev['대가'] = -(cnet + onet)
            else:
                ev['대가'] = cnet + onet
            if cash and not others:
                ev['현금'] = 'Y'
            elif others and not cash:
                ev['현금'] = 'N'
            elif cash and others:
                ev['현금'] = 'Y'
        texts = [x for ln in vl for x in (ln.memo, ln.memo2)]
        inv_texts = [x for ln in gl for x in (ln.memo, ln.memo2)]
        ev['청산'] = bool(LIQ_STRONG.search(' '.join(texts)) or LIQ_WEAK.search(' '.join(inv_texts)))
        ev['지배력상실적요'] = bool(CONTROL_LOSS.search(' '.join(texts)))
        ev['적요유형'] = _type_from_memo(inv_texts)
        used = list(gl) + [ln for ln in (cash if (single or by_date) else []) if ev['현금'] == 'Y'] + (gains if single else [])
        ev['근거'] = list(OrderedDict.fromkeys(ln.ref() for ln in used))
        ev['_lines'] = used
        return ev

    # ------------------------------------------------------------ 피투자회사 쪽
    def capital_events(self):
        out = []
        for co, lines in self.J.items():
            if self.kind.get(co) not in ('종속', '') or co == self.parent:
                continue
            for key, vl in self.vouchers(co, lines).items():
                capl = [ln for ln in vl if self.cat(co, ln) in CAP]
                if not capl or all('closing' in ln.flags for ln in vl):
                    continue
                ts = [ln for ln in capl if '자기주식' in ln.acct_norm and self.cat(co, ln) == '자본조정']
                oth = [ln for ln in capl if ln not in ts]
                tsn = sum(ln.debit - ln.credit for ln in ts)
                capn = sum(ln.credit - ln.debit for ln in oth)
                rel = [ln for ln in vl if self.cat(co, ln) == RE_CAT]
                ren = sum(ln.credit - ln.debit for ln in rel)
                ext = capn + ren - tsn
                if any('closing' in ln.flags for ln in capl):
                    continue
                cap_amt = max(sum(ln.credit for ln in capl), sum(ln.debit for ln in capl))
                s_typ, K = None, None
                if ext > 0:
                    if tsn < 0 and capn <= -tsn:
                        s_typ, K = '자기주식처분', ext
                    elif capn > 0:
                        s_typ, K = '유상증자', ext
                elif ext < 0:
                    if tsn > 0 and capn >= 0:
                        s_typ, K = '자기주식취득', -ext
                    elif capn < 0:
                        s_typ, K = '유상감자', -ext
                else:
                    has_cap_cr = any(ln.credit and self.cat(co, ln) == '자본금' for ln in oth)
                    has_cap_dr = any(ln.debit and self.cat(co, ln) == '자본금' for ln in oth)
                    if capn > 0 and ren < 0:
                        s_typ = '주식배당'
                    elif capn == 0 and tsn == 0 and has_cap_cr:
                        s_typ = '무상증자'
                    elif capn < 0 and ren > 0:
                        s_typ = '무상감자' if has_cap_dr else '결손보전'
                    elif tsn < 0 and ren < 0:
                        s_typ = '이익소각'
                    elif tsn < 0 and capn < 0:
                        s_typ = '무상감자'
                    K = cap_amt
                m_typ = _type_from_memo([x for ln in vl for x in (ln.memo, ln.memo2)])
                typ = s_typ
                if m_typ:
                    if m_typ in NOOP and ext == 0:
                        typ = m_typ
                    elif m_typ in PAID and ext != 0 and ((m_typ in UP) == (ext > 0)):
                        typ = m_typ
                        if K is None:
                            K = abs(ext)
                issue_cost = None
                if typ == '유상증자':
                    issue_cost = sum(ln.debit for ln in oth)
                dates = [ln.date for ln in vl if ln.date]
                out.append(dict(회사=co, 일자=min(dates) if dates else None, 유형=typ, 순자산=K, 바깥=ext, 발행비=issue_cost, 전표=key,
                                근거=list(OrderedDict.fromkeys(ln.ref() for ln in vl)), _lines=list(vl), 쓰임=False, 금액=cap_amt,
                                청산=bool(LIQ_STRONG.search(' '.join(x for ln in vl for x in (ln.memo, ln.memo2) if x)))))
        return out

    # ------------------------------------------------------------ 명세·명부
    def statements(self):
        """반환 {(보유, 대상): dict(기초, 기말, 기초금액, 기말금액, 증가, 감소, 출처, 근거)}, 명세의 연결회사 밖 종목 목록."""
        st, outside = {}, []
        for t in self.tables:
            kind = str(t.get('종류') or '')
            co = t.get('회사') or ''
            rows = t.get('행') or []
            labels = list(OrderedDict.fromkeys(k for r in rows for k in r if not k.startswith('_')))
            name_col = next((l for l in labels if NAME_HEAD.search(re.sub(r'\s+', '', l))), None)
            if not name_col:
                continue
            cols = {}
            for l in labels:
                if l == name_col:
                    continue
                n = re.sub(r'[\s|]+', '', l)
                per = '기초' if re.search(r'기초|전기말|전기|期初|변동전|취득전', n) else ('기말' if re.search(r'기말|당기말|期末|변동후|현재', n) else '')
                if re.search(r'지분율|비율|%', n):
                    f = 'pct'
                elif re.search(r'주식수|주수|보유주식', n):
                    f = 'shares'
                elif re.search(r'장부', n):
                    f = 'book'
                elif re.search(r'증가|취득액|당기취득', n):
                    f = 'inc'
                elif re.search(r'감소|처분액|당기처분', n):
                    f = 'dec'
                elif re.search(r'원가', n):
                    f = 'cost'
                else:
                    continue
                cols.setdefault((f, per or '기말'), l)
            is_reg = '주주' in kind or '주주' in name_col
            if is_reg:
                tot = defaultdict(float)
                for r in rows:
                    for per in ('기초', '기말'):
                        c = cols.get(('shares', per))
                        if c and r.get(c) not in (None, ''):
                            tot[per] += float(to_num(r.get(c))[0])
            for r in rows:
                nm = r.get(name_col)
                if nm in (None, ''):
                    continue
                book = co
                tgt, how = self._resolve_name(book, nm)
                vals = {}
                for per in ('기초', '기말'):
                    p = _pct(r.get(cols[('pct', per)])) if ('pct', per) in cols else None
                    if p is None and is_reg and ('shares', per) in cols and tot.get(per):
                        sh = r.get(cols[('shares', per)])
                        p = round(float(to_num(sh)[0]) / tot[per], 6) if sh not in (None, '') else 0.0
                    if p is None and ('pct', per) in cols and r.get(cols[('pct', per)]) in (None, ''):
                        p = 0.0
                    vals[per] = p
                    bk = cols.get(('book', per))
                    vals[per + '금액'] = int(to_num(r.get(bk))[0]) if bk and r.get(bk) not in (None, '') else (0 if bk else None)
                for f in ('inc', 'dec'):
                    c = cols.get((f, '기말'))
                    vals[f] = int(to_num(r.get(c))[0]) if c and r.get(c) not in (None, '') else (0 if c else None)
                if is_reg:
                    if tgt and tgt != co:
                        key = (tgt, co)
                        cur = st.get(key) or {}
                        st[key] = dict(cur, 기초=vals['기초'], 기말=vals['기말'], 출처='주주명부', 명부행=r.get('_행'))
                    continue
                if tgt and tgt != co and how != '후보':
                    key = (co, tgt)
                    cur = st.get(key) or {}
                    new = dict(기초금액=vals['기초금액'], 기말금액=vals['기말금액'], 증가=vals['inc'], 감소=vals['dec'], 명세행=r.get('_행'))
                    if cur.get('출처') != '주주명부':
                        new.update(기초=vals['기초'], 기말=vals['기말'], 출처='투자주식 명세')
                    st[key] = dict(cur, **{k: v for k, v in new.items()})
                else:
                    outside.append(dict(보유회사=co, 이름=str(nm), 후보=tgt if how == '후보' else None, 기초=vals['기초'], 기말=vals['기말'],
                                        기초금액=vals['기초금액'], 기말금액=vals['기말금액'], 행=r.get('_행')))
        return st, outside

    def _resolve_name(self, book, nm):
        t, st = self.pd.resolve(book, '', str(nm), '')
        if st == '확정' and t:
            return t, '확정'
        if st == '자기':
            return book, '자기'
        t2, _ = self.names.find(nm)
        if t2:
            return t2, '확정'
        if st == '후보' and t:
            return t, '후보'
        return None, ''

    # ------------------------------------------------------------ 계정 기초·기말
    def acct_balance(self, co, acct_name):
        """계정대사의 기초·기말(차변 +). 없으면 (None, None)."""
        nm = norm_account(acct_name)
        for x in self.recon:
            if x.get('회사') == co and norm_account(x.get('계정명')) == nm:
                return x.get('기초'), x.get('잔액기말')
        return None, None

    # ------------------------------------------------------------ 본 처리
    def run(self):
        R = self.res
        hev = self.holder_events()
        sev = self.capital_events()
        st, outside = self.statements()
        self.st = st
        in_period = lambda d: d is not None and self.start and self.end and self.start <= d <= self.end  # noqa: E731
        # 대상 회사별 계정 전용 여부(같은 계정에 다른 대상 회사 줄이 있는지)
        acct_targets = defaultdict(set)
        for e in hev:
            acct_targets[(e['보유회사'], norm_account(e['계정']))].add(e['대상회사'])
        # 신규 취득 판정: (보유, 대상) 첫 증가
        first_inc = {}
        for e in sorted(hev, key=lambda x: (x['일자'] or dt.date.min)):
            if e['대상회사'] and e['판단'] != '후보' and (e['변동'] > 0) and (e['보유회사'], e['대상회사']) not in first_inc:
                first_inc[(e['보유회사'], e['대상회사'])] = e
        for (h, t), e in first_inc.items():
            new, why = self.is_new(h, t, e, acct_targets, in_period)
            e['신규'], e['신규근거'] = new, why
        # 양쪽 맞추기
        rows = []
        for se in sorted(sev, key=lambda x: (x['일자'] or dt.date.min)):
            typ = se['유형']
            if typ in PAID:
                want = 1 if typ in UP else -1
                cands = [e for e in hev if not e['쓰임'] and e['대상회사'] == se['회사'] and e['판단'] != '후보' and e['대체'] is None
                         and (e['변동'] > 0) == (want > 0) and e['변동'] != 0 and e['일자'] and se['일자']
                         and abs((e['일자'] - se['일자']).days) <= self.window]
                cands.sort(key=lambda e: (abs((e['일자'] - se['일자']).days), abs(abs(e['변동']) - (se['순자산'] or 0))))
                he = cands[0] if cands else None
                if he is not None:
                    he['쓰임'] = True
                    se['쓰임'] = True
                    if he.get('신규'):
                        he['설립'] = se
                        continue
                rows.append(self._row_capital(se, he))
            elif typ in NOOP:
                se['쓰임'] = True
                rows.append(self._row_capital(se, None))
            else:
                self.ask(se['회사'], f"{self.cq(se['회사'])} 장부의 {_iso(se['일자'])} 자본 변동 {won(se['금액'])}{_vno(se.get('전표'))}이 어떤 거래(증자, 감자, 자기주식, "
                                    f"무상증자 등)인지 알려 주시겠어요?")
                R.evidence += self._ev_lines('자본 변동(성격 확인)', se['회사'], se['회사'], se['_lines'])
        for e in sorted(hev, key=lambda x: (x['일자'] or dt.date.min)):
            if e['쓰임']:
                continue
            t = e['대상회사']
            if t is None and e['이름']:
                t2 = self.names.similar(e['이름'])
                if t2 is not None:
                    t = e['대상회사'] = t2
                    e['판단'] = '후보'
            if t is None or e['판단'] == '후보':
                if e['변동'] > 0 and self.cat(e['보유회사'], '', e['계정']) == INV:
                    if e['판단'] == '후보':
                        self.sign(e['보유회사'], t, e['일자'], '비슷한 이름 확인', e['변동'], e['근거'], '후보', e['이름'])
                        self.ask(e['보유회사'], f"{self.cq(e['보유회사'])} 장부의 {_iso(e['일자'])} {e['이름']} 출자 {won(e['변동'])}{_vno(e['전표'])}에서 출자 대상이 "
                                                f"연결회사 {josa(self.cq(t), '과', '와')} 같은 회사인지 확인해 주시겠어요?")
                    else:
                        self.sign(e['보유회사'], None, e['일자'], '연결회사 목록에 없는 곳 출자', e['변동'], e['근거'], '', e['이름'])
                        self.ask(e['보유회사'], (f"{self.cq(e['보유회사'])} 장부에 {_iso(e['일자'])} {e['이름']} 출자 {won(e['변동'])}{_vno(e['전표'])}이 있습니다. "
                                                 f"{josa(e['이름'], '을', '를')} 연결 범위에 넣을지 알려 주시겠어요?" if e['이름'] else
                                                 f"{self.cq(e['보유회사'])} 장부의 {_iso(e['일자'])} 출자 {won(e['변동'])}"
                                                 f"({_vno(e['전표'], bare=True)}{('상대 거래처 ' + e['상대거래처']) if e.get('상대거래처') else '상대 거래처 확인 필요'})이 어느 회사에 대한 것인지, "
                                                 f"연결 범위에 넣을 회사인지 알려 주시겠어요?"))
                    R.evidence += self._ev_lines('연결범위 징후', e['보유회사'], e['이름'], e['_lines'])
                elif e['변동'] < 0 and e['청산']:
                    self.sign(e['보유회사'], None, e['일자'], '청산 관련 적요', -e['변동'], e['근거'], '', e['이름'])
                continue
            if e['대체'] == '단계취득':
                rows.append(self._row_holder(e, '단계취득'))
                self._company_new(e, step=True)
                continue
            if e['변동'] > 0:
                if e.get('신규'):
                    self._company_new(e)
                    continue
                if e.get('신규') is None and first_inc.get((e['보유회사'], t)) is e:
                    self.ask(t, f"{self.cq(e['보유회사'])} 장부의 {_iso(e['일자'])} {self.cq(t)} 주식 {won(e['변동'])} 증가가 신규 취득인지 추가 취득인지 "
                                f"알려 주시겠어요?")
                typ = e['적요유형'] if e['적요유형'] in ('유상증자', '자기주식처분') else '추가취득'
                rows.append(self._row_holder(e, typ))
                continue
            # 감소
            full = self.is_full(e, acct_targets)
            if e['대체'] == '잔여지분' or e['지배력상실적요']:
                rows.append(self._row_holder(e, '지배력상실'))
                self._company_disposal(e, full=False)
            elif full:
                self._company_disposal(e, full=True)
                self.sign(e['보유회사'], t, e['일자'], '투자주식 전액 감소', -e['변동'], e['근거'])
                if e['청산']:
                    self.sign(e['보유회사'], t, e['일자'], '청산 관련 적요', -e['변동'], e['근거'])
            else:
                after = (st.get((e['보유회사'], t)) or {}).get('기말')
                kind = self.kind.get(t, '')
                if after is not None and kind == '종속' and after < 0.5:
                    rows.append(self._row_holder(e, '지배력상실'))
                    self._company_disposal(e, full=False)
                else:
                    typ = e['적요유형'] if e['적요유형'] in ('유상감자', '자기주식취득') else '일부처분'
                    rows.append(self._row_holder(e, typ))
        # 종속기업 장부의 청산 적요
        for se in sev:
            if se['청산']:
                self.sign(se['회사'], se['회사'], se['일자'], '청산 관련 적요', se['금액'], se['근거'])
        for co, lines in self.J.items():
            if self.kind.get(co) == '종속':
                hit = [ln for ln in lines if LIQ_STRONG.search(f'{ln.memo} {ln.memo2}')]
                if hit and not any(s['대상회사'] == co and s['내용'] == '청산 관련 적요' for s in R.signs):
                    self.sign(co, co, hit[0].date, '청산 관련 적요', None, [ln.ref() for ln in hit])
        # 명세의 연결회사 밖 신규 종목
        seen = {norm_party(s['이름']) for s in R.signs}
        for o in outside:
            if (o['기초'] in (None, 0) and (o['기말'] or 0) > 0) or ((o['기초금액'] or 0) == 0 and (o['기말금액'] or 0) > 0):
                if norm_party(o['이름']) not in seen:
                    self.sign(o['보유회사'], o['후보'], None, '명세 신규 종목(연결회사 목록 밖)', o['기말금액'], [f"명세 {o['행']}행"], '', o['이름'])
        # 종속기업 시산표 잔액이 모두 0
        for co, bals in self.B.items():
            if self.kind.get(co) != '종속':
                continue
            tb = [b for b in bals if b.src_kind == 'tb' and b.is_leaf and (b.as_of == self.end or b.as_of is None)]
            if tb and all(not (b.close_signed or 0) for b in tb):
                self.sign(co, co, self.end, '기말 시산표 잔액 없음', 0, [])
        self._new_date = {cr['값'][0]: cr['값'][7] for cr in R.company_rows if cr['구분'] == '신규'}
        self._pcts(rows)
        for cr in R.company_rows:
            v = cr['값']
            if cr['구분'] != '신규':
                continue
            if any(r['값'][0] == v[0] and (r['값'][1] or '') > (v[7] or '') and r['값'][2] != '단계취득' for r in rows):
                v[5] = None
            if v[5] is None:
                cr['비고'] = (cr['비고'] + ', ' if cr['비고'] else '') + '지분율 확인'
                self.ask(v[0], f"{self.cq(v[0])} 취득 때 지배기업 지분율을 알려 주시겠어요? 주주명부나 투자주식 명세를 보내 주셔도 됩니다.")
        self._acq_equity()
        self._recon(hev, st)
        R.rows = rows
        self._existing()
        R.info['names'] = {c: self.cname(c) for c in self.kind}
        R.info['기간'] = (_iso(self.start), _iso(self.end))
        return R

    # ------------------------------------------------------------ 판정 도우미
    def is_new(self, h, t, e, acct_targets, in_period):
        s = self.st_get(h, t)
        if s and (s.get('기초금액') is not None or s.get('기초') is not None):
            zero = (s.get('기초금액') in (0, None)) and (s.get('기초') in (0, None))
            return zero, '명세 기초 0' if zero else '명세 기초 있음'
        row = self.inp['회사'].get(t)
        if row and len(row) > 7 and row[7]:
            d = parse_date(row[7])
            if d:
                return bool(in_period(d)), '입력 회사 시트 취득일'
        o, _ = self.acct_balance(h, e['계정'])
        if o is not None and o == 0:
            return True, '계정 기초 0'
        if o is not None and acct_targets.get((h, norm_account(e['계정']))) == {t} and o > 0:
            return False, '전용 계정 기초 있음'
        d = e['일자']
        if d is not None:
            ends = {self.end, self.start - dt.timedelta(days=1) if self.start else None}
            if any(b.src_kind == 'tb' and b.as_of and b.as_of not in ends and abs((b.as_of - d).days) <= 31 for b in self.B.get(t, [])):
                return True, '취득일 무렵 시산표'
        return None, '확인 필요'

    def st_get(self, h, t):
        return getattr(self, 'st', {}).get((h, t))

    def is_full(self, e, acct_targets):
        s = self.st_get(e['보유회사'], e['대상회사'])
        if s and (s.get('기말금액') is not None or s.get('기말') is not None):
            return (s.get('기말금액') in (0, None)) and (s.get('기말') in (0, None))
        _, c = self.acct_balance(e['보유회사'], e['계정'])
        if c == 0 and acct_targets.get((e['보유회사'], norm_account(e['계정']))) == {e['대상회사']}:
            return True
        return bool(e['청산'])

    # ------------------------------------------------------------ 행 만들기
    @staticmethod
    def _blank():
        return [None] * len(event_head())

    def _row_capital(self, se, he):
        v = self._blank()
        v[0], v[1], v[2] = se['회사'], _iso(se['일자']), se['유형']
        v[7] = se['순자산'] if se['유형'] in PAID or se['순자산'] else None
        if he is not None:
            v[5] = he['대가'] if he['대가'] is not None else abs(he['변동'])
            v[6] = he['현금'] or 'Y'
            v[10] = he['변동']
            if he['처분손익'] is not None:
                v[11], v[32] = he['처분손익계정'], he['처분손익']
        else:
            v[5], v[6] = 0, 'Y'
        if se['유형'] == '유상증자':
            v[33] = se['발행비']
        why = '피투자회사 자본 변동' + (f", 보유회사 {self.cq(he['보유회사'])} 투자주식 변동과 짝" if he is not None else ', 보유회사 납입 없음')
        lines = se['_lines'] + (he['_lines'] if he is not None else [])
        refs = list(OrderedDict.fromkeys(se['근거'] + (he['근거'] if he is not None else [])))
        holder = he['보유회사'] if he is not None else None
        self.res.evidence += self._ev_lines(f"{se['유형']} {_iso(se['일자'])}", holder or se['회사'], se['회사'], lines)
        return dict(값=v, 근거=refs, 비고=why, 보유회사=holder, 판단=he['판단'] if he is not None else '자기 장부', 확인=False, _sev=se, _hev=he)

    def _row_holder(self, e, typ):
        v = self._blank()
        v[0], v[1], v[2] = e['대상회사'], _iso(e['일자']), typ
        v[6] = e['현금']
        v[10] = e['변동']
        if typ == '단계취득':
            v[5] = e['대가']
            acct = e['대체계정']
            v[13] = '관계기업' if any(w in acct for w in ('관계', '공동', '지분법')) else ('FVOCI' if '기타포괄' in acct else
                                                                                   ('FVPL' if '당기손익' in acct else None))
            v[15] = e['대체금액']
        elif typ == '지배력상실':
            v[5] = e['대가']
            if e['대체'] == '잔여지분':
                v[30], v[31] = e['대체계정'], e['대체금액']
        else:
            v[5] = e['대가'] if e['대가'] is not None else abs(e['변동'])
        if e['처분손익'] is not None and e['변동'] < 0:
            v[11], v[32] = e['처분손익계정'], e['처분손익']
        notes = []
        if typ in PAID:
            notes.append('피투자회사 장부 없음')
            self.ask(e['대상회사'], f"{self.cq(e['대상회사'])}의 {_iso(e['일자'])} {typ} 때 {self.cq(e['대상회사'])} 순자산 변동액(증자·감자 총액)을 "
                                  f"알려 주시겠어요?")
        if e['판단'] == '적요':
            notes.append('대상 회사는 적요로 판단')
        elif e['판단'] == '전표 거래처':
            notes.append('대상 회사는 같은 전표 거래처로 판단')
        if e['현금'] is None:
            notes.append('대가 확인')
            self.ask(e['대상회사'], f"{self.cq(e['보유회사'])} 장부의 {_iso(e['일자'])} {self.cq(e['대상회사'])} 주식 거래{_vno(e['전표'])}의 대가와 "
                                  f"현금 지급 여부를 알려 주시겠어요?")
        if e['비현금']:
            notes.append('상대 계정 ' + ', '.join(e['비현금']))
        if typ == '단계취득' and v[13] is None:
            self.ask(e['대상회사'], f"{self.cq(e['대상회사'])}의 이전 보유지분 분류(관계기업, 기타포괄손익 공정가치, 당기손익 공정가치)를 알려 주시겠어요?")
        self.res.evidence += self._ev_lines(f'{typ} {_iso(e["일자"])}', e['보유회사'], e['대상회사'], e['_lines'])
        return dict(값=v, 근거=e['근거'], 비고=', '.join(notes) or '보유회사 투자주식 전표', 보유회사=e['보유회사'], 판단=e['판단'], 확인=False,
                    _hev=e, _sev=None)

    def _company_new(self, e, step=False):
        head = company_head()
        t = e['대상회사']
        v = [None] * len(head)
        v[0], v[1], v[2] = t, self.cname(t), self.kind.get(t) or None
        v[6], v[7], v[8] = e['계정'] or None, _iso(e['일자']), e['변동']
        s = self.st_get(e['보유회사'], t)
        note = ['단계취득' if step else ('설립 출자' if e.get('설립') else '신규 취득'), e.get('신규근거') or '']
        v[5] = s.get('기말') if s else None
        if e['현금'] == 'N':
            note.append('비현금 대가')
        lines = e['_lines'] + (e['설립']['_lines'] if e.get('설립') else [])
        refs = list(OrderedDict.fromkeys(e['근거'] + (e['설립']['근거'] if e.get('설립') else [])))
        self.res.evidence += self._ev_lines(f"신규 {_iso(e['일자'])}", e['보유회사'], t, lines)
        self.res.company_rows.append(dict(구분='신규', 값=v, 근거=refs, 비고=', '.join(x for x in note if x), 보유회사=e['보유회사'], 확인=False,
                                          _e=e))

    def _company_disposal(self, e, full):
        head = company_head()
        t = e['대상회사']
        v = [None] * len(head)
        v[0] = t
        v[10] = _iso(e['일자'])
        v[11] = e['대가']
        s = self.st_get(e['보유회사'], t)
        resid = 0 if full else (s.get('기말') if s else None)
        v[18] = resid
        note = ['전부 처분' if full else '지배력 상실', '청산' if e['청산'] else '']
        if resid is None:
            self.ask(t, f"{self.cq(e['보유회사'])} 장부의 {_iso(e['일자'])} {self.cq(t)} 주식 처분 뒤 남은 지분율을 알려 주시겠어요?")
        self.res.evidence += self._ev_lines(f"처분 {_iso(e['일자'])}", e['보유회사'], t, e['_lines'])
        self.res.company_rows.append(dict(구분='처분', 값=v, 근거=e['근거'], 비고=', '.join(x for x in note if x), 보유회사=e['보유회사'], 확인=False,
                                          _e=e))

    def _ev_lines(self, what, holder, target, lines):
        out = []
        for ln in lines:
            out.append([what, holder, target, ln.ref(), ln.date, ln.acct_name, ln.debit, ln.credit, ln.party_name, ln.memo])
        return out

    # ------------------------------------------------------------ 지분율 전후
    def _pcts(self, rows):
        by = defaultdict(list)
        for r in rows:
            by[r['값'][0]].append(r)
        for t, rs in by.items():
            rs.sort(key=lambda r: (r['값'][1] or ''))
            holder = next((r['보유회사'] for r in rs if r['보유회사']), None) or self._holder_of(t)
            s = self.st_get(holder, t) or {}
            first, last = s.get('기초'), s.get('기말')
            changes = [r for r in rs if r['값'][2] not in NOOP]
            acq = self._new_date.get(t)
            if acq and rs[0]['값'][2] != '단계취득' and acq <= (rs[0]['값'][1] or ''):
                first = None                    # 기중 취득 뒤 이벤트: 취득 때 지분율은 기초·기말로 알 수 없다
            cur = first
            for r in rs:
                v = r['값']
                v[3] = cur
                if v[2] in NOOP:
                    v[4] = cur
                elif changes and r is changes[-1]:
                    v[4] = last
                    cur = last
                else:
                    v[4] = None
                    cur = None
                if v[3] is None or v[4] is None:
                    r['비고'] = (r['비고'] + ', ' if r['비고'] else '') + '지분율 확인'
                    self.ask(t, f"{self.cq(t)}의 {v[1]} {v[2]} 전과 후의 지배기업 지분율을 알려 주시겠어요? 주주명부나 투자주식 명세를 보내 주셔도 됩니다.",
                             [v[1]])
                if s.get('출처'):
                    r['지분율출처'] = s['출처']

    def _holder_of(self, t):
        hs = [h for (h, x) in getattr(self, 'st', {}) if x == t]
        if self.parent in hs or not hs:
            return self.parent
        return hs[0]

    # ------------------------------------------------------------ 취득일 순자산(L37)
    def _acq_equity(self):
        for cr in self.res.company_rows:
            if cr['구분'] != '신규':
                continue
            t = cr['값'][0]
            if self.kind.get(t) != '종속':
                continue
            d = parse_date(cr['값'][7])
            vals, how = self.equity_at(t, d)
            if not vals:
                self.ask(t, f"{self.cq(t)}의 취득일({_iso(d)}) 기준 시산표를 보내 주시겠어요? 취득일 자본을 확인하려고 합니다.")
                continue
            for acct, (amt, note) in vals.items():
                self.res.acq_rows.append(dict(값=[t, acct, amt, how + (f', {note}' if note else '')], 근거=[how], 비고=how + (f', {note}' if note else ''),
                                              확인=False))

    def equity_at(self, co, d):
        """취득일 자본 계정 정상잔액(대변 +). 반환 ({계정: (금액, 비고)}, 근거)."""
        if d is None:
            return {}, ''
        bals = [b for b in self.B.get(co, []) if b.src_kind == 'tb' and b.is_leaf]
        near = sorted({b.as_of for b in bals if b.as_of and abs((b.as_of - d).days) <= 31}, key=lambda x: (abs((x - d).days), x))
        if near:
            asof = near[0]
            tb = [b for b in bals if b.as_of == asof]
            return self._equity_from({(b.acct_code, b.acct_name): b.close_signed or 0 for b in tb}, co, pl=True), f'시산표 {_iso(asof)}'
        opens = {}
        for x in self.recon:
            if x.get('회사') == co and x.get('기초') is not None:
                opens[(x.get('계정코드') or '', x.get('계정명'))] = x['기초']
        if not opens:
            return {}, ''
        if self.start and abs((d - self.start).days) <= 31 and d <= self.start + dt.timedelta(days=31):
            if d <= self.start:
                return self._equity_from(opens, co, pl=False), '기초 잔액'
        bal = dict(opens)
        for ln in self.J.get(co, []):
            if ln.date and ln.date <= d:
                k = (ln.acct_code or '', ln.acct_name)
                k = next((kk for kk in bal if norm_account(kk[1]) == ln.acct_norm), k)
                bal[k] = bal.get(k, 0) + ln.debit - ln.credit
        return self._equity_from(bal, co, pl=True), f'기초 잔액과 {_iso(d)}까지 분개 재구성'

    def _equity_from(self, bal, co, pl):
        eq, ni = OrderedDict(), 0
        re_key = None
        for (code, name), v in bal.items():
            cat = self.cat(co, code, name)
            g = CATEGORIES.get(cat, ('',))[0]
            if g == '자본':
                eq[name] = [-v, '']
                if cat == RE_CAT and re_key is None:
                    re_key = name
            elif g in ('수익', '비용') and pl:
                ni -= v
        if pl and ni:
            if re_key is None:
                re_key = '이익잉여금'
                eq[re_key] = [0, '']
            eq[re_key][0] += ni
            eq[re_key][1] = f'취득일까지 손익 {ni:,} 포함'
        return OrderedDict((k, (v[0], v[1])) for k, v in eq.items() if v[0] or v[1])

    # ------------------------------------------------------------ 명세 대사
    def _recon(self, hev, st):
        agg = defaultdict(lambda: [0, 0, []])
        for e in hev:
            if not e['대상회사'] or e['판단'] == '후보':
                continue
            a = agg[(e['보유회사'], e['대상회사'])]
            amt = e['변동']
            if e['대체'] == '잔여지분':
                amt = e['변동'] + e['대체금액']
            elif e['대체'] == '단계취득':
                amt = e['변동'] - e['대체금액']
            if amt > 0:
                a[0] += amt
            else:
                a[1] -= amt
            a[2] += e['근거'][:2]
        for (h, t), s in st.items():
            if s.get('출처') == '주주명부' and s.get('기초금액') is None:
                continue
            agg.setdefault((h, t), [0, 0, []])
        for (h, t), (inc, dec, refs) in sorted(agg.items()):
            s = st.get((h, t)) or {}
            self.res.recon.append(dict(보유회사=h, 대상회사=t, 명세기초=s.get('기초금액'), 분개증가=inc, 분개감소=dec, 명세기말=s.get('기말금액'),
                                       명세증가=s.get('증가'), 명세감소=s.get('감소'), 근거=refs[:4]))

    # ------------------------------------------------------------ 입력 폴더에 이미 있는 행
    def _existing(self):
        have = set()
        for r in self.inp['지분변동']:
            d = parse_date(r[1]) if len(r) > 1 else None
            have.add((str(r[0]).strip(), _iso(d), str(r[2]).strip() if len(r) > 2 and r[2] else ''))
        for r in self.res.rows:
            v = r['값']
            if (v[0], v[1], v[2]) in have:
                r['비고'] = (r['비고'] + ', ' if r['비고'] else '') + '입력 시트에 같은 행 있음'
                r['이미있음'] = True


def event_head():
    try:
        from consol_events import HEAD
        return list(HEAD)
    except ImportError:
        return [f'칸{i + 1}' for i in range(36)]


def company_head():
    try:
        from consol_io import SCHEMA
        return list(SCHEMA['00'][1]['회사'])
    except ImportError:
        return [f'칸{i + 1}' for i in range(25)]


def acq_head():
    try:
        from consol_io import SCHEMA
        return list(SCHEMA['00'][1]['취득시 자본'])
    except ImportError:
        return ['회사코드', '계정과목', '취득일 금액(기능통화, 정상잔액)', '비고']


def scan(work, input_folder=None, window=WINDOW):
    return Scanner(work, input_folder, window).run()


# ---------------------------------------------------------------- 과거 지분 변동 이력(최초 연결)
HIST_HEAD = ['일자', '보유회사', '대상회사', '유형', '투자주식 변동', '투자주식 누계', '대가', '피투자회사 순자산 변동', '구간', '근거 전표', '비고']
FOUND_RE = re.compile(r'설립|창립|법인\s*설립|설립\s*출자|설립\s*자본금')


class History:
    """지배기업(보유회사) 투자주식 원장 여러 해와 종속기업 자본 전표로 취득 이후 지분 변동 이력 초안을 만든다.

    최초 연결(전기 연결정산표 없음)에서 취득일부터 개시일(당기 시작일) 전까지의 지분 변동을 찾는 데 쓴다.
    재료: 분개장 또는 계정별원장(여러 연도 그대로 넣어도 된다. 기간 밖 일자는 parse 에서 참고로만 남는다), 관계사 거래처 사전.
    대상 회사별 첫 증가 = 설립 출자(피투자회사 자본 납입 전표와 짝이거나 적요에 설립) 또는 취득, 이후 증가 = 유상증자(짝) 또는 추가취득,
    감소 = 지배력상실(잔여지분 대체·적요), 전부 처분(누계 0), 유상감자·자기주식취득(짝 또는 적요), 일부처분.
    피투자회사 자본 전표 중 짝이 없는 것 = 무상증자·주식배당 등 또는 지배기업이 참여하지 않은 증자·감자.
    입력 폴더 회사 시트 취득일이 있으면 그날 이전 증가는 '취득 전'으로 비고에 남긴다(행은 지우지 않는다).
    """

    def __init__(self, work, input_folder=None, window=WINDOW):
        self.sc = Scanner(work, input_folder, window)
        self.window = window

    def run(self):
        sc = self.sc
        hev = [e for e in sc.holder_events() if e['대상회사'] and e['판단'] != '후보' and e['일자']]
        sev = [e for e in sc.capital_events() if e['일자']]
        acq_in = {}
        for c, r in sc.inp['회사'].items():
            if len(r) > 7 and r[7]:
                acq_in[c] = parse_date(r[7])
        rows, qs, used = [], [], set()

        def pair(e, up):
            cands = [x for x in sev if id(x) not in used and x['회사'] == e['대상회사'] and x['유형'] in PAID
                     and ((x['유형'] in UP) == up) and abs((x['일자'] - e['일자']).days) <= self.window]
            cands.sort(key=lambda x: (abs((x['일자'] - e['일자']).days), abs((x['순자산'] or 0) - abs(e['변동']))))
            if cands:
                used.add(id(cands[0]))
                return cands[0]
            return None

        bal = defaultdict(int)
        seen = set()
        for e in sorted(hev, key=lambda x: (x['일자'], 0 if x['변동'] > 0 else 1)):
            h, t = e['보유회사'], e['대상회사']
            k = (h, t)
            memo = ' '.join(str(ln.memo or '') + ' ' + str(ln.memo2 or '') for ln in e['_lines'])
            note = []
            se = None
            if e['대체'] == '단계취득':
                typ = '단계취득'
            elif e['변동'] > 0:
                se = pair(e, True)
                if k not in seen:
                    if FOUND_RE.search(_nfkc(memo)) or (se is not None and not any(
                            x['회사'] == t and x['일자'] < se['일자'] for x in sev)):
                        typ = '설립 출자'
                    else:
                        typ = '취득'
                        if se is not None:
                            note.append('피투자회사 증자와 같은 무렵이라 설립 출자인지 확인')
                else:
                    typ = '유상증자' if se is not None else (e['적요유형'] if e['적요유형'] in ('유상증자', '자기주식처분') else '추가취득')
            else:
                se = pair(e, False)
                after = bal[k] + e['변동']
                if e['대체'] == '잔여지분' or e['지배력상실적요']:
                    typ = '지배력상실'
                elif after == 0:
                    typ = '전부 처분'
                elif se is not None:
                    typ = se['유형']
                else:
                    typ = e['적요유형'] if e['적요유형'] in ('유상감자', '자기주식취득') else '일부처분'
            bal[k] += e['변동']
            seen.add(k)
            ad = acq_in.get(t)
            if ad and e['일자'] < ad and e['변동'] > 0 and typ in ('취득', '설립 출자'):
                note.append(f'입력 취득일 {_iso(ad)} 전 증가')
            if e['판단'] == '적요':
                note.append('대상 회사는 적요로 판단')
            elif e['판단'] == '전표 거래처':
                note.append('대상 회사는 같은 전표 거래처로 판단')
            if (e['대가'] is None or e['현금'] is None) and typ not in ('단계취득',):
                note.append('대가 확인')                    # 현금 줄이 없는 원장(투자주식 계정별원장만)은 변동 금액을 대가로 두고 확인
            if e['처분손익'] is not None:
                note.append(f"처분손익 {won(e['처분손익'])}")
            refs = list(e['근거']) + (list(se['근거']) if se is not None else [])
            rows.append(dict(일자=_iso(e['일자']), 보유회사=h, 대상회사=t, 유형=typ, 변동=e['변동'], 누계=bal[k],
                             대가=e['대가'], 순자산=(se['순자산'] if se is not None else None), 구간=self._zone(e['일자']),
                             근거=list(OrderedDict.fromkeys(refs))[:8], 비고=', '.join(note)))
        # 피투자회사 장부에만 있는 자본 변동(무상증자, 지배기업 미참여 증자 등)
        for x in sorted(sev, key=lambda x: x['일자']):
            if id(x) in used:
                continue
            h = sc._holder_of(x['회사'])
            if x['유형'] is None:
                qs.append(dict(대상=x['회사'], 문구=f"{sc.cq(x['회사'])} 장부의 {_iso(x['일자'])} 자본 변동 {won(x['금액'])}{_vno(x.get('전표'))}이 "
                                                  f"어떤 거래(증자, 감자, 자기주식, 무상증자 등)인지 알려 주시겠어요?"))
                continue
            typ = x['유형'] if x['유형'] in NOOP else f"{x['유형']}(지배기업 미참여)"
            rows.append(dict(일자=_iso(x['일자']), 보유회사=h, 대상회사=x['회사'], 유형=typ, 변동=0, 누계=bal.get((h, x['회사'])),
                             대가=0 if x['유형'] in PAID else None, 순자산=x['순자산'], 구간=self._zone(x['일자']), 근거=x['근거'][:8],
                             비고='피투자회사 장부만'))
        rows.sort(key=lambda r: (r['대상회사'], r['일자']))
        # 같은 대상 회사의 누계를 일자순으로 다시 매긴다(피투자회사 행은 직전 누계)
        run = defaultdict(int)
        for r in rows:
            k = (r['보유회사'], r['대상회사'])
            run[k] += r['변동'] or 0
            r['누계'] = run[k]
        for r in rows:
            if r['유형'] == '취득' and '설립 출자인지 확인' in r['비고']:
                qs.append(dict(대상=r['대상회사'], 문구=f"{sc.cq(r['보유회사'])} 장부의 {r['일자']} {sc.cq(r['대상회사'])} 주식 {won(r['변동'])} 증가가 "
                                                       f"설립 때 출자인지, 다른 주주에게서 인수하신 것인지 알려 주시겠어요?"))
        for i, q in enumerate(qs, 1):
            q['번호'] = i
        names = {c: sc.cname(c) for c in sc.kind}
        return dict(이력=rows, 질문=qs, 기간=(_iso(sc.start), _iso(sc.end)), names=names)

    def _zone(self, d):
        st = self.sc.start
        if st and d < st:
            return '개시일 전'
        if self.sc.end and d > self.sc.end:
            return '기준일 후'
        return '당기'


def history(work, input_folder=None, window=WINDOW):
    return History(work, input_folder, window).run()
