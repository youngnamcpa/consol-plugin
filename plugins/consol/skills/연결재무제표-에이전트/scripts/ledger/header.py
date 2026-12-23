# -*- coding: utf-8 -*-
"""머리글 자동 탐지와 열 매핑(동의어 사전, 금지 조합, 값 검증), 확신하지 못한 열의 여쭙기 문구.

detect(rows) -> Header
  rows: 시트 상위 줄(값 튜플 목록). 상위 30줄에서 머리글 점수가 가장 높은 줄을 고른다.
  바로 위 줄이 묶음 머리(차변|대변 위의 기초·당기·기말)면 두 줄을 합쳐 읽는다.
Header.cols = {표준 필드: 열 번호(0부터)}, Header.fingerprint = 머리글 문자열 해시(양식 지문).
"""
import hashlib
import re

from .common import norm_head, to_num, parse_date, brn_of, is_number_cell, col_letter, josa

# 표준 필드 -> 동의어(norm_head 뒤 값). 앞에 있는 필드가 먼저 열을 가져간다.
SYN = {
    'open_dr': ['기초차변', '전기이월차변', '기초잔액차변', '전월이월차변', '期初借方余额', '期初借方', 'openingdebit', 'opendr'],
    'open_cr': ['기초대변', '전기이월대변', '기초잔액대변', '전월이월대변', '期初贷方余额', '期初贷方', 'openingcredit', 'opencr'],
    'close_dr': ['차변잔액', '기말차변', '기말잔액차변', '期末借方余额', '期末借方', 'closingdebit', 'closedr'],
    'close_cr': ['대변잔액', '기말대변', '기말잔액대변', '期末贷方余额', '期末贷方', 'closingcredit', 'closecr'],
    'sum_dr': ['차변합계', '합계차변', '차변누계', '연누계차변', '本年累计借方', '累计借方'],
    'sum_cr': ['대변합계', '합계대변', '대변누계', '연누계대변', '本年累计贷方', '累计贷方'],
    'period_dr': ['당기차변', '당기발생차변', '당월차변', '本期借方发生额', '本期借方', '借方发生额', 'perioddebit'],
    'period_cr': ['당기대변', '당기발생대변', '당월대변', '本期贷方发生额', '本期贷方', '贷方发生额', 'periodcredit'],
    'open': ['전기이월', '전월이월', '기초잔액', '기초', '이월잔액', '전기말잔액', '期初余额', 'openingbalance', 'beginningbalance'],
    'date': ['전표일자', '회계일자', '일자', '날짜', '거래일자', '결의일', '결의일자', '작성일', '작성일자', '전기일', '전기일자', '기표일자',
             '발생일자', '日期', '记账日期', '凭证日期', 'postingdate', 'documentdate', 'date'],
    'year': ['연도', '년도', '년', '年'],
    'month': ['월', '月'],
    'day': ['일', '日'],
    'voucher_no': ['전표번호', '결의번호', '전표no', '전표', '번호', 'no', '凭证字号', '凭证号', '凭证编号', 'documentno', 'journalno',
                   'voucherno', 'docno', 'slipno', 'documentnumber'],
    'voucher_type': ['전표종류', '전표구분', '전표유형', '凭证字', '凭证类别', 'doctype', 'documenttype'],
    'dc_flag': ['차대구분', '차대', '借贷方向', '方向', 'dc', 'drcr', '구분'],
    'acct_code': ['계정코드', '과목코드', '계정과목코드', '科目代码', '科目编码', 'glaccount', 'glcode', 'acccode', 'accountcode', 'accountno'],
    'acct_name': ['계정과목', '계정명', '계정과목명', '과목', '과목명', '계정', '科目名称', '科目', '会计科目', 'accountname', 'glaccountname',
                  'account', 'glname'],
    'sub_acct': ['보조계정', '세목', '세목명', '보조과목', '辅助核算', '辅助科目', 'subaccount'],
    'party_code': ['거래처코드', '거래처번호', '거래처cd', '客户编码', '供应商编码', '往来单位编码', 'vendorcode', 'customercode', 'vendor',
                   'customer', 'partnercode'],
    'party_name': ['거래처명', '거래처', '상호', '관리항목', '업체명', '업체', '거래선', '客户', '供应商', '往来单位', '客户名称', '供应商名称',
                   'vendorname', 'customername', 'partnername', 'partner'],
    'party_brn': ['사업자번호', '사업자등록번호', '등록번호', '税号', '纳税人识别号', 'taxid', 'brn', 'vatno'],
    'debit': ['차변', '차변금액', '借方', '借方金额', 'debit', 'dr', 'debitamount'],
    'credit': ['대변', '대변금액', '贷方', '贷方金额', 'credit', 'cr', 'creditamount'],
    'balance': ['잔액', '기말잔액', '期末余额', '余额', 'endingbalance', 'balance', 'closingbalance'],
    'fc_amount': ['외화금액', '원화외금액', '原币金额', '외화', 'foreignamount', 'fcamount'],
    'amount_signed': ['금액', 'amount', '원화금액', '발생액', '本位币金额', 'localamount'],
    'currency': ['통화', '통화코드', '币别', '币种', 'currency', 'curr'],
    'fx_rate': ['환율', '汇率', 'exchangerate', 'fxrate'],
    'memo': ['적요', '적요란', '내역', '摘要', 'description', '내용', '거래내역', 'text'],
    'memo2': ['개별적요', '비고', '상세적요', 'remark', 'remarks', '备注'],
    'dept': ['부서', '사용부서', '부서명', '사업부', '部门', 'department', 'costcenter'],
    'project': ['프로젝트', '项目', 'project'],
    'cancel': ['취소일자', '취소자', '정정전표번호', '취소', '정정'],
}
# 포함일치로 그 필드가 되면 안 되는 낱말(정확일치는 허용하지 않는 것만 별도)
FORBID = {
    'voucher_no': ['사업자', '등록', '계좌', '일자', '구분', '주민', '법인', '거래처', '계정', '카드', '전화', '정정', '취소', '과목', '코드'],
    'acct_code': ['거래처', '부서', '프로젝트', '사업자'],
    'acct_name': ['코드', 'code', '번호', '보조'],
    'debit': ['잔액', '누계', '이월', '합계', '기초', '기말', '외화', '당기'],
    'credit': ['잔액', '누계', '이월', '합계', '기초', '기말', '외화', '당기'],
    'balance': ['차변', '대변', '외화', '기초', '이월'],
    'amount_signed': ['외화', '잔액', '차변', '대변', '원화외'],
    'party_name': ['코드', '번호', '사업자'],
    'party_code': ['명'],
    'date': ['취소', '작성자'],
    'memo': ['개별', '상세'],
    'open': ['차변', '대변'],
    'dc_flag': [],
}
EXACT_ONLY = {'year', 'month', 'day', 'dc_flag', 'open'}   # 포함일치를 쓰지 않는 필드
CONTAINS_MIN = 2
_TOT = re.compile(r'^(합계|총계|소계|누계|월계|일계|합|계|合计|总计|小计|本月合计|本年累计|total|subtotal|전기이월|차기이월|전월이월)(\(?건수:?\d+\)?)?$', re.I)

FIELD_KR = {
    'date': '전표일자', 'voucher_no': '전표번호', 'voucher_type': '전표종류', 'dc_flag': '차대 구분', 'acct_code': '계정코드',
    'acct_name': '계정과목', 'sub_acct': '보조계정', 'party_code': '거래처코드', 'party_name': '거래처명', 'party_brn': '사업자번호',
    'debit': '차변', 'credit': '대변', 'balance': '잔액', 'amount_signed': '금액', 'fc_amount': '외화금액', 'currency': '통화',
    'fx_rate': '환율', 'memo': '적요', 'memo2': '개별적요', 'dept': '부서', 'project': '프로젝트', 'cancel': '취소·정정',
    'open': '기초잔액', 'open_dr': '기초 차변', 'open_cr': '기초 대변', 'close_dr': '차변잔액', 'close_cr': '대변잔액',
    'sum_dr': '차변합계', 'sum_cr': '대변합계', 'period_dr': '당기 차변', 'period_cr': '당기 대변', 'year': '연도', 'month': '월', 'day': '일',
}
AMOUNT_FIELDS = ('debit', 'credit', 'balance', 'amount_signed', 'open', 'open_dr', 'open_cr', 'close_dr', 'close_cr', 'sum_dr', 'sum_cr',
                 'period_dr', 'period_cr')
DC_VALUES = {'차변': 'D', '대변': 'C', '차': 'D', '대': 'C', '借': 'D', '贷': 'C', '貸': 'C', 'd': 'D', 'c': 'C', 'dr': 'D', 'cr': 'C',
             'debit': 'D', 'credit': 'C', '1': 'D', '2': 'C'}

# 자료 종류별 꼭 있어야 하는 필드(하나라도 확정 못 하면 계산하지 않고 여쭙는다)
REQUIRED = {
    'journal': [('date',), ('voucher_no',), ('acct_name', 'acct_code'), ('debit', 'amount_signed'), ('credit', 'amount_signed')],
    'ledger': [('debit', 'amount_signed'), ('credit', 'amount_signed')],
    'tb': [('acct_name', 'acct_code'), ('close_dr', 'balance', 'amount_signed', 'sum_dr')],
    'party_balance': [('party_name', 'party_code'), ('balance', 'amount_signed', 'close_dr')],
    'party_master': [('party_name',)],
    'table': [],
}


class Header:
    def __init__(self):
        self.row = None            # 머리글 줄 번호(0부터, 상위 줄 목록 기준)
        self.rows_used = 1         # 머리글 줄 수(2단이면 2)
        self.labels = []           # 열별 원문 머리글(2단이면 '위|아래')
        self.cols = {}             # 필드 -> 열
        self.how = {}              # 필드 -> exact / contains / neighbor / spec
        self.ambiguous = {}        # 필드 -> [열 후보]
        self.dropped = {}          # 필드 -> 값 검증 실패 사유
        self.fingerprint = ''
        self.score = 0.0
        self.meta = {}             # 머리글 위 줄: totals(숫자만 있는 줄), unit, period, title

    def as_dict(self):
        return dict(머리행=None if self.row is None else self.row + 1, 머리줄수=self.rows_used, 지문=self.fingerprint,
                    열={f: col_letter(j) for f, j in self.cols.items()}, 머리글={col_letter(j): self.labels[j] for j in sorted(set(self.cols.values()))
                                                                           if j < len(self.labels)},
                    판정={f: self.how.get(f) for f in self.cols}, 애매={f: [col_letter(j) for j in v] for f, v in self.ambiguous.items()},
                    값검증제외=self.dropped, 메타={k: v for k, v in self.meta.items() if k != 'title'})


def _cells(row):
    return [norm_head(v) if v is not None else '' for v in row]


def _match(field, cell):
    """(점수, 방식). 3 = 정확일치, 1 = 포함일치."""
    if not cell:
        return 0, None
    syns = SYN[field]
    if cell in syns:
        return 3, 'exact'
    if field in EXACT_ONLY:
        return 0, None
    if any(w in cell for w in FORBID.get(field, [])):
        return 0, None
    for s in syns:
        if len(s) >= CONTAINS_MIN and s in cell and not s.isascii():
            return 1, 'contains'
        if len(s) >= 4 and s.isascii() and s in cell:
            return 1, 'contains'
    return 0, None


def _row_score(cells, nxt):
    hit = 0.0
    seen = set()
    for c in cells:
        if not c:
            continue
        best = 0
        for f in SYN:
            sc, _ = _match(f, c)
            if sc > best and (f, c) not in seen:
                best = sc
        hit += best
    filled = [c for c in cells if c]
    if len(filled) < 2:
        return 0.0
    strs = sum(1 for c in filled if not re.fullmatch(r'[\d,.\-]+', c)) / len(filled)
    num = 0.0
    if nxt:
        tot = sum(1 for r in nxt for v in r if v not in (None, ''))
        num = (sum(1 for r in nxt for v in r if is_number_cell(v)) / tot) if tot else 0
    return hit + strs + num


def _assign(cells):
    cols, how, amb = {}, {}, {}
    used = set()
    for f in SYN:
        exact = [j for j, c in enumerate(cells) if j not in used and _match(f, c)[1] == 'exact']
        cont = [j for j, c in enumerate(cells) if j not in used and _match(f, c)[1] == 'contains']
        pick = exact or cont
        if not pick:
            continue
        if f in ('voucher_no', 'date', 'acct_name', 'debit', 'credit') and len(exact) > 1:
            amb[f] = exact
        j = pick[0]
        cols[f], how[f] = j, ('exact' if exact else 'contains')
        used.add(j)
    # 단독 '코드': 바로 오른쪽 열로 판정
    for j, c in enumerate(cells):
        if c != '코드' or j in used:
            continue
        right = j + 1
        if cols.get('party_name') == right and 'party_code' not in cols:
            cols['party_code'], how['party_code'] = j, 'neighbor'
            used.add(j)
        elif cols.get('acct_name') == right and 'acct_code' not in cols:
            cols['acct_code'], how['acct_code'] = j, 'neighbor'
            used.add(j)
    return cols, how, amb


def _merge_two(top, bottom):
    """2단 머리글: 위 줄이 묶음 라벨이면 아래 칸 앞에 붙인다(병합 셀은 왼쪽 값을 오른쪽으로 채움)."""
    out, cur = [], ''
    n = max(len(top), len(bottom))
    for j in range(n):
        t = top[j] if j < len(top) else None
        b = bottom[j] if j < len(bottom) else None
        if t not in (None, ''):
            cur = str(t)
        elif b in (None, ''):
            cur = ''
        lab = (f'{cur}{b}' if cur and b not in (None, '') else (b if b not in (None, '') else cur))
        out.append(lab)
    return out


def detect(rows, scan=30, generic=False):
    h = Header()
    best, best_i = 0.0, None
    scores = [_row_score(_cells(row), rows[i + 1:i + 4]) for i, row in enumerate(rows[:scan])]
    if scores and max(scores) >= 4:
        best = max(scores)
        best_i = next(i for i, sc in enumerate(scores) if sc >= best - 1.5)   # 같은 머리글이 반복되면 첫 줄
    if (best_i is None or best < 4) and generic:
        # 일반 표(투자주식 명세, 주주명부): 글자 칸 3개 이상이고 다음 줄에 숫자가 있는 첫 줄
        for i, row in enumerate(rows[:scan]):
            txt = [v for v in row if v not in (None, '') and not is_number_cell(v)]
            nxt = rows[i + 1] if i + 1 < len(rows) else ()
            if len(txt) >= 3 and len(txt) == sum(1 for v in row if v not in (None, '')) and any(is_number_cell(v) for v in nxt):
                best_i, best = i, 4.0
                break
    if best_i is None or best < 4:
        return h
    labels = [v for v in rows[best_i]]
    cells = _cells(labels)
    cols, how, amb = _assign(cells)
    first = best_i
    # 2단 머리글 시도: 위 줄 또는 아래 줄을 합쳐 더 많은 필드가 잡히면 채택
    for top_i in (best_i - 1, best_i):
        if top_i < 0 or top_i + 1 >= len(rows):
            continue
        top, bot = rows[top_i], rows[top_i + 1]
        if any(sum(1 for v in r if v not in (None, '')) < 2 or any(is_number_cell(v) for v in r) for r in (top, bot)):
            continue
        merged = _merge_two(top, bot)
        c2, h2, a2 = _assign(_cells(merged))
        if len(c2) > len(cols) + 1:
            labels, cols, how, amb, first = merged, c2, h2, a2, top_i
            h.rows_used = 2
    best_i = first
    h.row, h.score = best_i, best
    h.labels = [str(v) if v is not None else '' for v in labels]
    h.cols, h.how, h.ambiguous = cols, how, amb
    h.fingerprint = hashlib.sha1('|'.join(_cells(labels)).encode('utf-8')).hexdigest()[:12]
    h.meta = above_meta(rows[:best_i])
    return h


def above_meta(rows):
    """머리글 위 줄: 숫자만 있는 줄(파일 합계), 단위, 기간, 제목."""
    meta = {'title': []}
    for r in rows:
        vals = [v for v in r if v not in (None, '')]
        if not vals:
            continue
        if all(is_number_cell(v) for v in vals):
            meta['totals'] = [to_num(v)[0] for v in vals]
            continue
        txt = ' '.join(str(v) for v in vals)
        meta['title'].append(txt)
        if re.search(r'단위\s*[:：]?\s*백만\s*원', txt):
            meta['unit'] = 1_000_000
        elif re.search(r'단위\s*[:：]?\s*천\s*원', txt):
            meta['unit'] = 1000
        ds = re.findall(r'(\d{4}[-./년]\s*\d{1,2}[-./월]\s*\d{1,2})', txt)
        if ds:
            meta['period'] = [str(parse_date(x)) for x in ds if parse_date(x)]
    return meta


def apply_spec(h, spec, rows):
    """사용자가 확정한 매핑(머리행 1부터, 열 문자)을 적용한다."""
    from .common import col_letter as _cl  # noqa: F401
    if spec.get('머리행'):
        h.row = int(spec['머리행']) - 1
        h.labels = [str(v) if v is not None else '' for v in rows[h.row]]
        h.meta = above_meta(rows[:h.row])
        h.fingerprint = hashlib.sha1('|'.join(_cells(rows[h.row])).encode('utf-8')).hexdigest()[:12]
    for f, letter in (spec.get('열') or {}).items():
        if letter in (None, ''):
            h.cols.pop(f, None)
            continue
        j = _col_index(letter)
        for g in [g for g, k in h.cols.items() if k == j and g != f]:
            h.cols.pop(g)
        h.cols[f], h.how[f] = j, 'spec'
        h.ambiguous.pop(f, None)
    return h


def _col_index(letter):
    if isinstance(letter, int):
        return letter
    n = 0
    for ch in str(letter).strip().upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def validate(h, data_rows):
    """값 검증(상위 200행 표본). 실패한 필드는 매핑을 취소하고 사유를 남긴다."""
    hk = [norm_head(x) for x in h.labels]

    def is_head(r):
        return sum(1 for a, b in zip([norm_head(v) if v is not None else '' for v in r], hk) if a and a == b) >= 2

    def is_total(r):
        return any(isinstance(v, str) and _TOT.match(re.sub(r'[\s\[\]<>]', '', v)) for v in r)

    sample = [r for r in data_rows[:200] if any(v not in (None, '') for v in r) and not is_head(r) and not is_total(r)]
    if not sample:
        return h

    def col(f):
        j = h.cols[f]
        return [r[j] for r in sample if j < len(r) and r[j] not in (None, '')]

    for f in list(h.cols):
        if h.how.get(f) == 'spec':
            continue
        vals = col(f)
        if not vals:
            continue
        if f == 'date':
            ok = sum(1 for v in vals if parse_date(v)) / len(vals)
            if ok < 0.8:
                h.dropped[f] = f'날짜 변환 {ok:.0%}'
        elif f in AMOUNT_FIELDS or f == 'fc_amount':
            ok = sum(1 for v in vals if to_num(v)[1]) / len(vals)
            if ok < 0.95:
                h.dropped[f] = f'숫자 변환 {ok:.0%}'
        elif f == 'party_brn':
            ok = sum(1 for v in vals if brn_of(v)[0] in ('brn', 'personal')) / len(vals)
            if ok < 0.5:
                h.dropped[f] = f'사업자번호 형식 {ok:.0%}'
        elif f == 'voucher_no':
            if len(set(map(str, vals))) >= len(sample) and len(sample) >= 10:
                h.dropped[f] = '모든 줄 번호가 달라 전표번호로 보기 어려움'
        elif f == 'dc_flag':
            ok = sum(1 for v in vals if str(v).strip().lower() in DC_VALUES) / len(vals)
            if ok < 0.9:
                h.dropped[f] = '차변·대변 값이 아님'
    for f in h.dropped:
        h.cols.pop(f, None)
    return h


def guess_kind(h):
    c = h.cols
    has_amt = any(f in c for f in ('debit', 'credit', 'amount_signed'))
    if ('close_dr' in c and 'close_cr' in c) or ('sum_dr' in c and 'sum_cr' in c) or ('open_dr' in c and 'period_dr' in c):
        return 'tb'
    if 'balance' in c and ('date' in c or 'year' in c) and has_amt:
        return 'ledger'
    if 'date' in c and has_amt and ('voucher_no' in c):
        return 'journal'
    if 'date' in c and has_amt:
        return 'ledger'
    if ('party_name' in c or 'party_code' in c) and ('balance' in c or 'amount_signed' in c):
        return 'party_balance'
    if ('acct_name' in c or 'acct_code' in c) and ('balance' in c or 'amount_signed' in c):
        return 'tb'
    if 'party_name' in c and not has_amt:
        return 'party_master'
    return 'table'


def missing_required(h, kind, account_block=False):
    out = []
    for alts in REQUIRED.get(kind, []):
        if kind == 'ledger' and account_block and alts == ('acct_name', 'acct_code'):
            continue
        if not any(f in h.cols for f in alts):
            if alts == ('date',) and all(f in h.cols for f in ('year', 'month', 'day')):
                continue
            if alts == ('debit', 'amount_signed') and 'credit' in h.cols and 'dc_flag' in h.cols:
                continue
            out.append(alts)
    return out


def _examples(rows, j, field_hint, n=2):
    ex = []
    for r in rows[:60]:
        if j < len(r) and r[j] not in (None, ''):
            v = r[j]
            if field_hint in ('party_name', 'party_brn') or (isinstance(v, str) and len(v) > 12):
                t = '거래처명' if field_hint == 'party_name' else '문자'
            elif is_number_cell(v) and not re.fullmatch(r'0\d+', str(v)):
                t = '숫자'
            else:
                t = str(v)[:10]
            if t not in ex:
                ex.append(t)
        if len(ex) >= n:
            break
    return ex


def questions(label, kind, h, data_rows, missing, extra=None):
    """확신하지 못한 열을 정중하게 여쭙는 문구 목록. 각 항목 dict(필드, 후보, 추정, 문구)."""
    kind_kr = {'journal': '분개장', 'ledger': '계정별원장', 'tb': '시산표', 'party_balance': '거래처별 잔액표',
               'party_master': '거래처 목록', 'table': '자료'}.get(kind, '자료')
    items = []
    for alts in missing:
        f = alts[0]
        cands = []
        for j, lab in enumerate(h.labels):
            if j in h.cols.values() or not lab:
                continue
            cands.append(j)
        cands = cands[:3]
        guess = None
        if f == 'voucher_no':
            for j in cands:
                vals = [r[j] for r in data_rows[:200] if j < len(r) and r[j] not in (None, '')]
                if vals and len(set(map(str, vals))) < len(vals):
                    guess = j
                    break
        cand_txt = ', '.join(f'{col_letter(j)}열 {h.labels[j]}(값 예: {", ".join(_examples(data_rows, j, f)) or "빈 칸"})' for j in cands)
        txt = f"{josa(FIELD_KR.get(f, f), '으로', '로')} 쓸 열을 골라 주시겠어요?"
        if cand_txt:
            txt += f' 후보: {cand_txt}.'
        if guess is not None:
            txt += f' 제 추정은 {col_letter(guess)}열입니다.'
        items.append(dict(필드=f, 후보=[col_letter(j) for j in cands], 추정=col_letter(guess) if guess is not None else None, 문구=txt))
    for f, js in h.ambiguous.items():
        items.append(dict(필드=f, 후보=[col_letter(j) for j in js], 추정=col_letter(js[0]),
                          문구=f'{FIELD_KR.get(f, f)} 머리글이 {", ".join(col_letter(j) + "열" for j in js)}에 함께 있습니다. '
                               f'어느 열을 쓸지 알려 주시겠어요? 제 추정은 {col_letter(js[0])}열입니다.'))
    for q in extra or []:
        items.append(q)
    if not items:
        return []
    head = f"회계사님, {label} {josa(kind_kr, '을', '를')} 읽다가 확실히 정하지 못한 것이 {len(items)}가지 있습니다."
    tail = '답을 주시면 이 양식으로 기억해 두고 다음부터는 묻지 않겠습니다.'
    for i, it in enumerate(items, 1):
        it['번호'] = i
    return [dict(자료=label, 머리=head, 항목=items, 끝=tail)]
