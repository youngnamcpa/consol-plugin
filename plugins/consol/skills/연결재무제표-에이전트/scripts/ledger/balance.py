# -*- coding: utf-8 -*-
"""잔액 자료 파서(시산표, 거래처별 잔액명세, 거래처 목록, 일반 표)와 분개장 집계 대사.

parse_balance(src, tmp=None, specs=None, as_of=None) -> BalanceResult
  시산표: 계층 줄(대괄호·꺾쇠 머리, 합계·총계, 점 계층 코드의 비잎 코드, 아래 줄 합과 같은 금액)은 is_leaf=False 로 두고
          집계에서 뺀다. 잎 판정 뒤 L07(잎 차변잔액 합 = 대변잔액 합) 확인.
  거래처잔액: 시트마다 계정(시트명, 머리글 위 제목, src 계정, 계정 열 순서로 찾음). 거래처 칸이 비면 위 값을 채운다.
ledger_balances(journal_result) -> [BalanceLine]   계정별원장의 기초·기말(원장 잔액 재계산 결과)
reconcile(lines, closes, opens=None) -> [dict]      계정별: 기초 + 분개장 차변 - 대변 = 잔액 자료 기말, 차이
reconcile_parties(party_lines, closes)              거래처잔액 계정 합 = 시산표 같은 계정 잔액(L05)
"""
import re
from collections import OrderedDict, defaultdict

from . import header as H
from .common import to_num, code_str, split_account, norm_account, norm_party, brn_of, parse_date
from .schema import BalanceLine
from .source import prepare, kind_of, label, file_id, TOTAL_RE, OPEN_RE, cell_key, bracketed
from .journal import JournalResult


class BalanceResult(JournalResult):
    def __init__(self, src):
        super().__init__(src)
        self.balances = []
        self.sheets = []
        self.rows = []            # 일반 표: [{머리글: 값}]

    def summary(self):
        d = super().summary()
        d['잔액줄수'] = len(self.balances)
        d['시트'] = self.sheets or d['시트']
        return d


_GROUP = re.compile(r'^\s*[\[<〈《【(].*[\]>〉》】)]\s*$')
_SUMWORD = re.compile(r'(총계|합계|소계)$')   # '평가손익누계' 같은 계정명이 있어 누계는 넣지 않는다


def _sign_close(r, cols, unit):
    g = lambda f: to_num(r[cols[f]])[0] * unit if f in cols and cols[f] < len(r) else 0  # noqa: E731
    vals = {f: g(f) for f in ('open_dr', 'open_cr', 'period_dr', 'period_cr', 'sum_dr', 'sum_cr', 'close_dr', 'close_cr', 'balance',
                              'amount_signed', 'open', 'debit', 'credit')}
    return vals


def parse_balance(src, tmp=None, specs=None, as_of=None):
    res = BalanceResult(src)
    try:
        book, preps = prepare(src, tmp, specs)
    except Exception as e:
        res.status, res.error, res.detail = 'error', '파일을 열지 못함(파일 형식이나 암호를 확인해 주시겠어요?)', f'{type(e).__name__} {str(e)[:120]}'
        return res
    kind = kind_of(src) or (preps[0].kind if preps else None)
    res.kind = kind
    if not preps:
        res.status = 'question'
        res.questions = [dict(자료=res.label, 머리=f'회계사님, {res.label} 자료에서 머리글 줄을 찾지 못했습니다.',
                              항목=[dict(번호=1, 필드='머리행', 후보=[], 추정=None,
                                       문구='머리글(계정과목, 거래처, 잔액 같은 제목)이 몇 번째 줄에 있는지 알려 주시겠어요?')],
                              끝='답을 주시면 이 양식으로 기억해 두고 다음부터는 묻지 않겠습니다.')]
        book.close()
        return res
    res.header, res.sheet = preps[0].header, preps[0].sheet
    as_of = as_of or (parse_date(src.get('기준일')) if src.get('기준일') else None)
    for p in preps:
        res.sheets.append(p.sheet)
        if kind == 'tb':
            _tb(res, p, as_of)
        elif kind == 'party_balance':
            _party_balance(res, p, as_of, len(preps) > 1)
        elif kind == 'party_master':
            _party_master(res, p)
        else:
            _table(res, p)
    book.close()
    if res.questions:
        res.status = 'question'
    elif res.failed:
        res.status = 'fail'
    return res


def _iter(p):
    h = p.header
    start = h.row + h.rows_used
    for i, r in enumerate(p.book.rows(p.sheet)):
        if i < start:
            continue
        yield i + 1, r


def _tb(res, p, as_of):
    h = p.header
    miss = H.missing_required(h, 'tb')
    if miss or h.ambiguous:
        res.questions += H.questions(res.label, 'tb', h, p.sample(), miss)
        return
    cols, unit = h.cols, h.meta.get('unit') or 1
    company, sid = res.src.get('회사') or '', file_id(res.src)
    rows = []
    for rowno, r in _iter(p):
        res.counts['원본'] += 1
        code = code_str(r[cols['acct_code']]) if 'acct_code' in cols and cols['acct_code'] < len(r) else ''
        raw = r[cols['acct_name']] if 'acct_name' in cols and cols['acct_name'] < len(r) else None
        c2, name, pre = split_account(raw) if raw not in (None, '') else ('', '', '')
        code = code or c2
        v = _sign_close(r, cols, unit)
        if not code and not name:
            if any(v.values()):
                res.counts['합계'] += 1
            else:
                res.counts['공백'] += 1
            continue
        nm = norm_account(name)
        group = bool(_GROUP.match(str(raw or ''))) or bool(_SUMWORD.search(nm)) or bool(TOTAL_RE.match(cell_key(name)))
        if 'close_dr' in cols or 'close_cr' in cols:
            close = v['close_dr'] - v['close_cr']
        elif 'balance' in cols:
            close = v['balance']
        elif 'amount_signed' in cols:
            close = v['amount_signed']
        else:
            close = v['sum_dr'] - v['sum_cr']
        if 'open_dr' in cols or 'open_cr' in cols:
            opn = v['open_dr'] - v['open_cr']
        elif 'open' in cols:
            opn = v['open']
        else:
            opn = None
        rows.append(dict(row=rowno, code=code, name=name, norm=nm, pre=pre, group=group, v=v, close=close, open=opn))
    # 점 계층 코드: 다른 코드의 접두면 비잎
    codes = {x['code'] for x in rows if x['code']}
    for x in rows:
        c = x['code']
        if c and any(o != c and (o.startswith(c + '.') or (('.' not in c) and o.startswith(c) and '.' in o)) for o in codes):
            x['group'] = True
    # 산술 확인: 코드 없는 줄의 금액이 바로 아래 연속 줄(둘 이상) 합과 같으면 비잎
    key = 'close'
    from .accounts import classify
    for i, x in enumerate(rows):
        if x['group'] or x['code'] or not x[key] or classify(x['name'])[0]:
            continue                      # 사전에 있는 계정명(현금, 매출채권 등)은 금액이 우연히 같아도 잎으로 둔다
        acc = 0
        for j in range(i + 1, len(rows)):
            y = rows[j]
            if y['group']:
                break
            acc += y[key]
            if acc == x[key] and j - i >= 2:
                x['group'] = True
                break
    leaf_dr = leaf_cr = 0
    for x in rows:
        flags = set()
        if x['pre']:
            flags.add('cost_' + x['pre'])
        bl = BalanceLine(company=company, src_id=sid, src_sheet=p.sheet, src_row=x['row'], src_kind='tb', as_of=as_of,
                         acct_code=x['code'], acct_name=x['name'], acct_norm=x['norm'], level=None, is_leaf=not x['group'],
                         open_dr=x['v']['open_dr'] or None, open_cr=x['v']['open_cr'] or None, period_dr=x['v']['period_dr'] or None,
                         period_cr=x['v']['period_cr'] or None, sum_dr=x['v']['sum_dr'] or None, sum_cr=x['v']['sum_cr'] or None,
                         close_dr=x['v']['close_dr'] or None, close_cr=x['v']['close_cr'] or None, close_signed=x['close'],
                         open_signed=x['open'], flags=flags)
        res.balances.append(bl)
        if bl.is_leaf:
            res.counts['데이터'] += 1
            if x['close'] > 0:
                leaf_dr += x['close']
            else:
                leaf_cr -= x['close']
        else:
            res.counts['합계'] += 1
    tot = sum(v for k, v in res.counts.items() if k != '원본')
    res.gate('L06', '원본 행 수 = 데이터 + 제외 행', tot == res.counts['원본'], f'원본 {res.counts["원본"]}, 분류 합 {tot}')
    res.gate('L07', '시산표 잎 계정 차변잔액 합 = 대변잔액 합', leaf_dr == leaf_cr,
             f'차변 {leaf_dr:,}, 대변 {leaf_cr:,}, 차이 {leaf_dr - leaf_cr:,}')


def _sheet_account(p, src, multi):
    """거래처잔액 표의 계정: 스캔대상목록 계정(시트 하나일 때) > 시트 이름 > 제목 앞부분 > 제목 속 사전 낱말."""
    if src.get('계정') and not multi:
        return split_account(src['계정'])[:2]
    nm = norm_account(p.sheet)
    if nm and not re.fullmatch(r'(sheet|시트|csv)?\d*', nm.lower()):
        return split_account(p.sheet)[:2]
    t = ' '.join(p.header.meta.get('title') or [])
    m = re.match(r'^\s*(.+?)\s*(거래처별|거래처|잔액명세|명세서|명세)', t)
    from .accounts import guess_from_text, classify
    if m and classify(m.group(1))[0]:
        return split_account(m.group(1))[:2]
    g = guess_from_text(t)
    if g:
        return '', g
    if src.get('계정'):
        return split_account(src['계정'])[:2]
    return None


def _party_balance(res, p, as_of, multi):
    h = p.header
    miss = H.missing_required(h, 'party_balance')
    acct = None if 'acct_name' in h.cols or 'acct_code' in h.cols else _sheet_account(p, res.src, multi)
    extra = []
    if acct is None and not ('acct_name' in h.cols or 'acct_code' in h.cols):
        extra.append(dict(필드='계정', 후보=[], 추정=None, 문구='이 거래처별 잔액표가 어느 계정의 명세인지 알려 주시겠어요?'))
    if miss or h.ambiguous or extra:
        res.questions += H.questions(res.label + (f' {p.sheet} 시트' if multi else ''), 'party_balance', h, p.sample(), miss, extra)
        return
    cols, unit = h.cols, h.meta.get('unit') or 1
    company, sid = res.src.get('회사') or '', file_id(res.src)
    prev_party = None
    acct_tot = defaultdict(int)
    total_row = None
    for rowno, r in _iter(p):
        res.counts['원본'] += 1
        g = lambda f: (r[cols[f]] if f in cols and cols[f] < len(r) else None)  # noqa: E731
        name = g('party_name')
        pcode = code_str(g('party_code'))
        v = _sign_close(r, cols, unit)
        allv = [g(f) for f in cols]
        if all(x in (None, '') for x in allv):
            res.counts['공백'] += 1
            continue
        lab = cell_key(name if name not in (None, '') else pcode)
        if TOTAL_RE.match(lab) or (name in (None, '') and not pcode and any(isinstance(x, str) and TOTAL_RE.match(cell_key(x)) for x in r)):
            res.counts['합계'] += 1
            total_row = v
            continue
        if OPEN_RE.match(lab):
            res.counts['이월·월계·누계'] += 1
            continue
        if 'acct_name' in cols or 'acct_code' in cols:
            c2, nm, _ = split_account(g('acct_name')) if g('acct_name') else ('', '', '')
            a = (code_str(g('acct_code')) or c2, nm)
            if not a[0] and not a[1]:
                a = acct
            acct = a
        flags = {'as_listed'}
        if name in (None, '') and not pcode:
            if prev_party is None:
                res.counts['공백'] += 1
                continue
            name, pcode = prev_party
            flags.add('filled')
        prev_party = (name, pcode)
        if 'balance' in cols:
            close = v['balance']
        elif 'close_dr' in cols:
            close = v['close_dr'] - v['close_cr']
        else:
            close = v['amount_signed']
        opn = v['open'] if 'open' in cols else None
        if close == 0 and not v['debit'] and not v['credit'] and not opn:
            res.counts['0원'] += 1
            continue
        bkind, brn = brn_of(g('party_brn'))
        bl = BalanceLine(company=company, src_id=sid, src_sheet=p.sheet, src_row=rowno, src_kind='party_balance', as_of=as_of,
                         acct_code=acct[0] if acct else '', acct_name=acct[1] if acct else '', acct_norm=norm_account(acct[1]) if acct else '',
                         is_leaf=True, party_code=pcode, party_name=str(name or '').strip(), party_norm=norm_party(name),
                         party_brn=brn if bkind in ('brn', 'personal') else '', period_dr=v['debit'] or None, period_cr=v['credit'] or None,
                         close_signed=close, open_signed=opn, flags=flags)
        res.balances.append(bl)
        res.counts['데이터'] += 1
        acct_tot[bl.acct_norm] += close
    tot = sum(v for k, v in res.counts.items() if k != '원본')
    res.gate('L06', f'원본 행 수 = 데이터 + 제외 행({p.sheet})', tot == res.counts['원본'], f'원본 {res.counts["원본"]}, 분류 합 {tot}')
    if total_row is not None and len(acct_tot) == 1:
        t = total_row['balance'] if 'balance' in cols else (total_row['close_dr'] - total_row['close_cr'] if 'close_dr' in cols
                                                          else total_row['amount_signed'])
        s = sum(acct_tot.values())
        res.gate('L02', f'거래처 합 = 합계 줄({p.sheet})', t == s, f'합계 줄 {t:,}, 거래처 합 {s:,}')


def _party_master(res, p):
    h = p.header
    miss = H.missing_required(h, 'party_master')
    if miss:
        res.questions += H.questions(res.label, 'party_master', h, p.sample(), miss)
        return
    cols = h.cols
    company, sid = res.src.get('회사') or '', file_id(res.src)
    for rowno, r in _iter(p):
        res.counts['원본'] += 1
        g = lambda f: (r[cols[f]] if f in cols and cols[f] < len(r) else None)  # noqa: E731
        name = g('party_name')
        if name in (None, ''):
            res.counts['공백'] += 1
            continue
        if TOTAL_RE.match(cell_key(name)):
            res.counts['합계'] += 1
            continue
        bkind, brn = brn_of(g('party_brn'))
        res.balances.append(BalanceLine(company=company, src_id=sid, src_sheet=p.sheet, src_row=rowno, src_kind='party_master',
                                        party_code=code_str(g('party_code')), party_name=str(name).strip(), party_norm=norm_party(name),
                                        party_brn=brn if bkind in ('brn', 'personal') else '', close_signed=0, is_leaf=True))
        res.counts['데이터'] += 1


def _table(res, p):
    """투자주식 명세·주주명부 등: 머리글 그대로 dict 행(2~4단계에서 해석)."""
    h = p.header
    labs = h.labels
    for rowno, r in _iter(p):
        res.counts['원본'] += 1
        if all(v in (None, '') for v in r):
            res.counts['공백'] += 1
            continue
        first = next((v for v in r if v not in (None, '')), None)
        if isinstance(first, str) and TOTAL_RE.match(cell_key(first)):
            res.counts['합계'] += 1
            continue
        res.rows.append(dict({labs[j]: v for j, v in enumerate(r) if j < len(labs) and labs[j] and v not in (None, '')}, _행=rowno,
                             _시트=p.sheet))
        res.counts['데이터'] += 1


def ledger_balances(jr):
    """계정별원장 파싱 결과에서 계정별 기초·기말 잔액 줄."""
    out = []
    for (code, name), a in jr.accounts.items():
        out.append(BalanceLine(company=jr.src.get('회사') or '', src_id=file_id(jr.src), src_sheet=jr.sheet, src_kind='ledger',
                               acct_code=code, acct_name=name, acct_norm=norm_account(name), is_leaf=True,
                               period_dr=a['차변'], period_cr=a['대변'], open_signed=a['기초'], close_signed=a['기말']))
    return out


def _akey(code, norm):
    return ('c', code) if code else ('n', norm)


def reconcile(lines, closes, opens=None):
    """계정별 대사. lines: 한 회사의 JournalLine, closes: 그 회사 잔액 자료 BalanceLine(잎만 씀).
    opens: {계정키: 기초 차변+} (공란이면 잔액 자료의 기초 칸, 그것도 없으면 '기초 미확인').
    반환 행 dict(계정코드, 계정명, 기초, 차변, 대변, 분개장기말, 잔액기말, 차이, 판정, 기초출처)."""
    names = {}
    agg = defaultdict(lambda: [0, 0])
    # 코드가 한쪽에만 있으면 이름으로 맞춘다
    use_code = bool(closes) and all(b.acct_code for b in closes if b.is_leaf) and all(ln.acct_code for ln in lines)
    for ln in lines:
        k = _akey(ln.acct_code if use_code else '', ln.acct_norm)
        agg[k][0] += ln.debit
        agg[k][1] += ln.credit
        names.setdefault(k, (ln.acct_code, ln.acct_name))
    cl, op, sm = {}, {}, {}
    for b in closes:
        if not b.is_leaf:
            continue
        k = _akey(b.acct_code if use_code else '', b.acct_norm)
        cl[k] = cl.get(k, 0) + (b.close_signed or 0)
        if b.sum_dr is not None or b.sum_cr is not None:
            a = sm.setdefault(k, [0, 0])
            a[0] += b.sum_dr or 0
            a[1] += b.sum_cr or 0
        if b.open_signed is not None:
            op[k] = op.get(k, 0) + b.open_signed
        names.setdefault(k, (b.acct_code, b.acct_name))
    out = []
    for k in sorted(set(agg) | set(cl), key=lambda x: (x[1])):
        dr, cr = agg.get(k, (0, 0))
        src = '잔액 자료 기초'
        if opens is not None and k in opens:
            o, src = opens[k], '원장 전기이월'
        elif k in op:
            o = op[k]
        else:
            o, src = None, '기초 미확인'
        close = cl.get(k)
        jclose = (o + dr - cr) if o is not None else None
        if close is None:
            st, diff = '잔액 자료에 없음', None
        elif o is None:
            o = close - (dr - cr)
            jclose = close
            if k in sm:
                # 합계 칸(전기이월 포함 누계): 분개장 차대를 뺀 나머지는 기초 한쪽에만 있어야 한다
                rd, rc = sm[k][0] - dr, sm[k][1] - cr
                from .accounts import classify, CATEGORIES
                if CATEGORIES.get(classify(names[k][1])[0], ('',))[0] in ('수익', '비용'):
                    diff = rd - rc if (rd or rc) else 0            # 손익 계정은 기초가 없다: 합계 칸 = 분개장 차대
                    diff = diff or (rd or rc)
                else:
                    diff = 0 if (rd >= 0 and rc >= 0 and min(rd, rc) == 0) else min(rd, rc)
                st, src = ('일치' if diff == 0 else '차이'), '합계 칸 역산'
            else:
                st, diff = '기초 역산', 0
        else:
            diff = close - jclose
            st = '일치' if diff == 0 else '차이'
        out.append(dict(계정코드=names[k][0], 계정명=names[k][1], 기초=o, 차변=dr, 대변=cr, 분개장기말=jclose, 잔액기말=close, 차이=diff,
                        판정=st, 기초출처=src))
    return out


def reconcile_parties(party_lines, closes):
    """거래처잔액 계정별 합 = 시산표 같은 계정 기말(L05). 반환 행 dict(계정명, 거래처합, 시산표, 차이)."""
    pt = defaultdict(int)
    for b in party_lines:
        pt[b.acct_norm] += b.close_signed or 0
    tb = defaultdict(int)
    for b in closes:
        if b.is_leaf:
            tb[b.acct_norm] += b.close_signed or 0
    out = []
    for k, v in pt.items():
        t = tb.get(k)
        # 거래처 잔액표는 정상잔액 양수로 적는 경우가 많다: 부호가 반대면 같은 금액으로 본다
        if t is not None and v == -t:
            v = t
        out.append(dict(계정명=k, 거래처합=v, 시산표=t, 차이=None if t is None else t - v))
    return out


OPEN_KEYS = OPEN_RE
