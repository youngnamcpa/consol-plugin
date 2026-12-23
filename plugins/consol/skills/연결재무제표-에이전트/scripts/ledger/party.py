# -*- coding: utf-8 -*-
"""관계사 거래처 사전(L00): 장부별 거래처를 연결회사 코드에 잇는다.

매칭 순서(앞에서 정해지면 멈춤)
  1 회계사 확정표(거래처확정.json)   2 사업자번호 정확일치   3 정규화 명칭 정확일치(공식명, 별칭, 옛 이름)
  4 유사 명칭(difflib 0.85 이상) 또는 포함관계: 후보   5 거래처 칸이 없는 장부의 적요 문자열 일치: 후보
명칭으로 확정된 거래처의 사업자번호는 그 회사 번호로 배워 같은 번호의 다른 거래처(지점 코드, 영문명)를 확정한다.
판정: 확정 / 후보(확인 요청) / 자기(장부 회사 자신) / 외부.  연결회사별 식별 현황은 확정 / 후보만 / 없음.

build(companies, journals, balances, confirmed=None) -> dict(사전 JSON)
PartyDict(data).resolve(book, party_code, party_name, brn) -> (대상회사 또는 None, 판정)
PartyDict(data).resolve_line(JournalLine) -> (대상회사 또는 None, 판정)   적요 장부는 적요 일치를 후보로 돌려준다
"""
import difflib
import json
import os
import re
import unicodedata
from collections import OrderedDict, defaultdict

from .common import norm_party, brn_of, old_names

SIM = 0.85
KIND_IC = ('지배', '종속')
ACCT_CLUE = re.compile(r'관계사|관계회사|특수관계|종속|계열|그룹사|본사|지사')


# ---------------------------------------------------------------- 연결회사 목록
def load_companies(input_folder=None, answers=None, alias=None):
    """연결회사 목록: 입력 폴더 회사 시트(코드, 회사명, 구분), 착수 답변 Q06·Q07, 별칭 파일 순서로 합친다.
    반환 [dict(코드, 구분, 명칭[], 사업자번호[])]. 사업자번호는 숫자 10자리."""
    cos = OrderedDict()

    def add(code, name=None, kind=None, brns=(), names=()):
        code = str(code or '').strip()
        if not code:
            return
        c = cos.setdefault(code, dict(코드=code, 구분=kind or '', 명칭=[], 사업자번호=[]))
        if kind and not c['구분']:
            c['구분'] = kind
        for n in ([name] if name else []) + list(names or []):
            n = str(n or '').strip()
            if n and n not in c['명칭']:
                c['명칭'].append(n)
        for b in brns or []:
            k, v = brn_of(b)
            if k == 'brn' and v not in c['사업자번호']:
                c['사업자번호'].append(v)

    if input_folder:
        for row in _company_rows(input_folder):
            add(row[0], row[1] if len(row) > 1 else None, row[2] if len(row) > 2 else None)
    if answers:
        a = json.load(open(answers, encoding='utf-8')) if isinstance(answers, str) else answers
        q6 = a.get('Q06') or {}
        par = q6.get('지배기업') or {}
        add(par.get('코드'), par.get('회사명'), '지배', par.get('사업자번호') and [par.get('사업자번호')])
        for s in q6.get('종속기업') or []:
            add(s.get('코드'), s.get('회사명'), '종속', s.get('사업자번호') and [s.get('사업자번호')])
        q7 = a.get('Q07')
        if isinstance(q7, dict):
            for s in q7.get('목록') or []:
                add(s.get('코드'), s.get('회사명'), s.get('구분') or '관계기업', s.get('사업자번호') and [s.get('사업자번호')])
    if alias:
        al = json.load(open(alias, encoding='utf-8')) if isinstance(alias, str) else alias
        for code, v in al.items():
            add(code, None, v.get('구분'), v.get('사업자번호') or [], v.get('명칭') or [])
    return list(cos.values())


def _company_rows(folder):
    import glob
    js = glob.glob(os.path.join(folder, '00_*.json'))
    if js:
        d = json.load(open(js[0], encoding='utf-8'))
        return [r for r in d.get('회사') or [] if r and r[0]]
    xs = [p for p in glob.glob(os.path.join(folder, '00_*.xlsx')) if not os.path.basename(p).startswith('~$')]
    if not xs:
        return []
    import openpyxl
    wb = openpyxl.load_workbook(xs[0], read_only=True, data_only=True)
    if '회사' not in wb.sheetnames:
        return []
    rows = [list(r[:3]) for i, r in enumerate(wb['회사'].iter_rows(values_only=True)) if i > 0 and r and r[0]]
    wb.close()
    return rows


# ---------------------------------------------------------------- 사전 만들기
def _names_index(companies):
    idx = defaultdict(set)
    for c in companies:
        for n in c['명칭']:
            for x in [n] + old_names(n):
                k = norm_party(x)
                if len(k) >= 2:
                    idx[k].add(c['코드'])
    return idx


def _brn_index(companies):
    idx = defaultdict(set)
    for c in companies:
        for b in c['사업자번호'] + c.get('학습 사업자번호', []):
            idx[b].add(c['코드'])
    return idx


def _ckey(book, code, norm):
    return f'{book}|{code}' if code else f'{book}|명:{norm}'


def _universe(journals, balances):
    """장부별 거래처 묶음. 코드가 있으면 (장부, 코드), 없으면 (장부, 정규화명)."""
    U = OrderedDict()
    for book, lines in journals.items():
        for ln in lines:
            if not ln.party_name and not ln.party_code:
                continue
            k = _ckey(book, ln.party_code, ln.party_norm)
            e = U.get(k)
            if e is None:
                e = U[k] = dict(장부회사=book, 거래처코드=ln.party_code, 거래처명=ln.party_name, 정규화명=ln.party_norm, 다른이름=[],
                                사업자번호=[], 줄수=0, 차변=0, 대변=0, 근거전표=[], 출처=[])
            _merge(e, ln.party_name, ln.party_brn, '분개장' if ln.src_kind == 'journal' else '원장')
            e['줄수'] += 1
            e['차변'] += ln.debit
            e['대변'] += ln.credit
            if len(e['근거전표']) < 5 and ln.ref() not in e['근거전표']:
                e['근거전표'].append(ln.ref())
    for book, bals in balances.items():
        for b in bals:
            if b.src_kind not in ('party_balance', 'party_master') or (not b.party_name and not b.party_code):
                continue
            k = _ckey(book, b.party_code, b.party_norm)
            if k not in U and not b.party_code:
                pass
            e = U.get(k)
            if e is None:
                e = U[k] = dict(장부회사=book, 거래처코드=b.party_code, 거래처명=b.party_name, 정규화명=b.party_norm, 다른이름=[],
                                사업자번호=[], 줄수=0, 차변=0, 대변=0, 근거전표=[], 출처=[])
            _merge(e, b.party_name, b.party_brn, '거래처잔액' if b.src_kind == 'party_balance' else '거래처목록')
    # 같은 장부에서 코드 없는 줄(잔액표)과 코드 있는 줄(분개장)이 같은 이름이면 코드 쪽에 합친다
    by_name = defaultdict(list)
    for k, e in U.items():
        by_name[(e['장부회사'], e['정규화명'])].append(k)
    for (book, nm), ks in by_name.items():
        coded = [k for k in ks if U[k]['거래처코드']]
        plain = [k for k in ks if not U[k]['거래처코드']]
        if len(coded) == 1 and plain:
            tgt = U[coded[0]]
            for k in plain:
                e = U.pop(k)
                for b in e['사업자번호']:
                    if b not in tgt['사업자번호']:
                        tgt['사업자번호'].append(b)
                for s in e['출처']:
                    if s not in tgt['출처']:
                        tgt['출처'].append(s)
    return U


def _merge(e, name, brn, src):
    name = str(name or '').strip()
    if name and name != e['거래처명'] and name not in e['다른이름']:
        e['다른이름'].append(name)
    if not e['거래처명'] and name:
        e['거래처명'], e['정규화명'] = name, norm_party(name)
    if brn and not brn.startswith('H') and brn not in e['사업자번호']:
        e['사업자번호'].append(brn)
    if src not in e['출처']:
        e['출처'].append(src)


def _match(e, companies, nidx, bidx, confirmed):
    key = _ckey(e['장부회사'], e['거래처코드'], e['정규화명'])
    if confirmed and key in confirmed:
        t = confirmed[key]
        return (None if t in ('외부', '', None) else t), ('확정' if t not in ('외부', '', None) else '외부'), '회계사 확정', None
    hits = set()
    for b in e['사업자번호']:
        hits |= bidx.get(b, set())
    if len(hits) == 1:
        return next(iter(hits)), '확정', '사업자번호', None
    if len(hits) > 1:
        return sorted(hits)[0], '후보', '사업자번호가 여러 회사에 걸림', None
    names = [e['거래처명']] + e['다른이름']
    for n in names:
        for x in [n] + old_names(n):
            k = norm_party(x)
            t = nidx.get(k)
            if t and len(t) == 1:
                return next(iter(t)), '확정', '명칭' if x == n else '옛 이름', None
    best, bt, why = 0.0, None, ''
    for n in names:
        k = norm_party(n)
        if len(k) < 2:
            continue
        for cn, codes in nidx.items():
            if len(cn) < 2 or len(codes) != 1:
                continue
            r = difflib.SequenceMatcher(None, k, cn).ratio()
            w = '유사 명칭'
            if (len(cn) >= 2 and cn in k) or (len(k) >= 2 and k in cn):
                r, w = max(r, 0.9), '명칭 포함'
            if r > best:
                best, bt, why = r, next(iter(codes)), w
    if best >= SIM:
        return bt, '후보', why, round(best, 3)
    return None, '외부', '', None


def _memo_scan(journals, companies, nidx, learned):
    """거래처 칸이 거의 빈 장부의 적요에서 연결회사 명칭을 찾는다(후보만)."""
    out = OrderedDict()
    books = []
    pats = defaultdict(set)
    for k, codes in nidx.items():
        if len(codes) == 1 and len(k) >= 2:
            pats[next(iter(codes))].add(k)
    for code, names in learned.items():
        for k in names:
            if len(k) >= 2:
                pats[code].add(k)
    for book, lines in journals.items():
        if not lines:
            continue
        with_party = sum(1 for ln in lines if ln.party_name or ln.party_code)
        if with_party / len(lines) > 0.1:
            continue
        books.append(book)
        for ln in lines:
            m = re.sub(r'[\s\W_]+', '', unicodedata.normalize('NFKC', f'{ln.memo} {ln.memo2}')).lower()
            if not m:
                continue
            for code, ks in pats.items():
                hit = next((k for k in sorted(ks, key=len, reverse=True) if k in m), None)
                if not hit:
                    continue
                key = f'{book}|적요:{code}'
                e = out.get(key)
                if e is None:
                    e = out[key] = dict(장부회사=book, 거래처코드='', 거래처명=f'적요에 {hit}', 정규화명=hit, 다른이름=[], 사업자번호=[],
                                        줄수=0, 차변=0, 대변=0, 근거전표=[], 출처=['적요'], 대상회사=code, 판정='후보' if code != book else '자기',
                                        근거='적요 문자열 일치', 유사도=None)
                e['줄수'] += 1
                e['차변'] += ln.debit
                e['대변'] += ln.credit
                if len(e['근거전표']) < 5 and ln.ref() not in e['근거전표']:
                    e['근거전표'].append(ln.ref())
    return out, books


def build(companies, journals, balances, confirmed=None):
    companies = [dict(c, **{'학습 사업자번호': list(c.get('학습 사업자번호', []))}) for c in companies]
    byc = {c['코드']: c for c in companies}
    U = _universe(journals, balances)
    nidx = _names_index(companies)
    for _ in range(4):
        bidx = _brn_index(companies)
        changed = False
        for e in U.values():
            t, st, why, sim = _match(e, companies, nidx, bidx, confirmed or {})
            if t == e['장부회사'] and st == '확정':
                st = '자기'
            e.update(대상회사=t, 판정=st, 근거=why, 유사도=sim)
            if st == '확정' and why in ('명칭', '옛 이름', '회계사 확정') and t in byc:
                for b in e['사업자번호']:
                    c = byc[t]
                    if b not in c['사업자번호'] and b not in c['학습 사업자번호'] and not any(
                            b in (o['사업자번호'] + o['학습 사업자번호']) for o in companies if o['코드'] != t):
                        c['학습 사업자번호'].append(b)
                        changed = True
        if not changed:
            break
    learned = defaultdict(set)
    for e in U.values():
        if e['판정'] == '확정' and e['대상회사']:
            for n in [e['거래처명']] + e['다른이름']:
                learned[e['대상회사']].add(norm_party(n))
    memo, memo_books = _memo_scan(journals, companies, nidx, learned)
    entries = list(U.values()) + list(memo.values())
    # 식별 현황과 교차 확인
    ic = [c['코드'] for c in companies if c['구분'] in KIND_IC or not c['구분']]
    books = list(OrderedDict.fromkeys(list(journals) + list(balances)))
    status = []
    seen = defaultdict(lambda: dict(확정=0, 후보=0))
    for e in entries:
        if e['대상회사'] and e['판정'] in ('확정', '후보'):
            seen[(e['장부회사'], e['대상회사'])][e['판정']] += 1
    for b in books:
        for t in ic + [c['코드'] for c in companies if c['코드'] not in ic]:
            if t == b:
                continue
            s = seen.get((b, t), dict(확정=0, 후보=0))
            st = '확정' if s['확정'] else ('후보만' if s['후보'] else '없음')
            status.append(dict(장부회사=b, 대상회사=t, 판정=st, 확정=s['확정'], 후보=s['후보'],
                               구분=byc[t]['구분'] if t in byc else ''))
    cross = []
    stmap = {(x['장부회사'], x['대상회사']): x['판정'] for x in status}
    for (b, t), st in stmap.items():
        if st == '확정' and t in books and stmap.get((t, b)) == '없음':
            cross.append(dict(장부회사=b, 대상회사=t, 내용='상대 장부에서 이 회사를 찾지 못함'))
    clue = OrderedDict()
    for book, lines in journals.items():
        n = sum(1 for ln in lines if ACCT_CLUE.search(ln.acct_name or ''))
        if n:
            clue[book] = n
    return dict(연결회사=companies, 거래처=entries, 식별현황=status, 교차확인=cross, 계정단서=clue, 적요장부=memo_books)


# ---------------------------------------------------------------- 조회
class PartyDict:
    def __init__(self, data):
        self.data = data
        self.companies = {c['코드']: c for c in data.get('연결회사', [])}
        self.by_code, self.by_name, self.memo = {}, {}, defaultdict(list)
        for e in data.get('거래처', []):
            if e['거래처코드']:
                self.by_code[(e['장부회사'], e['거래처코드'])] = e
            if e.get('출처') == ['적요']:
                self.memo[e['장부회사']].append(e)
            elif e['정규화명']:
                self.by_name.setdefault((e['장부회사'], e['정규화명']), e)
        self.nidx = _names_index(list(self.companies.values()))
        self.bidx = _brn_index(list(self.companies.values()))
        self.memo_books = set(data.get('적요장부', []))
        self._mpat = None

    @classmethod
    def load(cls, path):
        return cls(json.load(open(path, encoding='utf-8')))

    def resolve(self, book, party_code='', party_name='', brn=''):
        e = None
        if party_code:
            e = self.by_code.get((book, party_code))
        if e is None and party_name:
            e = self.by_name.get((book, norm_party(party_name)))
        if e is not None:
            return e.get('대상회사'), e.get('판정')
        fake = dict(장부회사=book, 거래처코드=party_code, 거래처명=party_name or '', 정규화명=norm_party(party_name), 다른이름=[],
                    사업자번호=[brn] if brn else [])
        t, st, _, _ = _match(fake, list(self.companies.values()), self.nidx, self.bidx, {})
        if t == book and st == '확정':
            st = '자기'
        return t, st

    def resolve_line(self, ln):
        if ln.party_code or ln.party_name:
            return self.resolve(ln.company, ln.party_code, ln.party_name, ln.party_brn)
        if ln.company in self.memo_books:
            m = re.sub(r'[\s\W_]+', '', unicodedata.normalize('NFKC', f'{ln.memo} {ln.memo2}')).lower()
            for e in self.memo[ln.company]:
                if e['정규화명'] and e['정규화명'] in m:
                    return e['대상회사'], e['판정']
        return None, '외부'

    def ic_codes(self):
        return [c for c, v in self.companies.items() if v.get('구분') in KIND_IC or not v.get('구분')]


def confirmations_from_rows(rows):
    """확인용 엑셀 행(dict: 장부회사, 거래처코드, 정규화명, 대상회사, 확인)을 확정표로.
    확인 = O(맞음) / X(외부) / 회사코드(그 회사로 바꿈). 반환 {키: 대상회사 또는 '외부'}."""
    out = {}
    for r in rows:
        mark = str(r.get('확인') or '').strip()
        if not mark:
            continue
        key = _ckey(r['장부회사'], r.get('거래처코드') or '', r.get('정규화명') or '')
        if mark.upper() in ('O', 'Y', '예', '맞음'):
            out[key] = r.get('대상회사') or '외부'
        elif mark.upper() in ('X', 'N', '아니오', '외부'):
            out[key] = '외부'
        else:
            out[key] = mark
    return out
