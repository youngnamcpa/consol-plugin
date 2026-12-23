# -*- coding: utf-8 -*-
"""분개장·계정별원장 파서: 원천 한 개를 표준 전표 줄로.

parse_journal(src, tmp=None, specs=None, period=None) -> JournalResult
  행 분류(공백, 반복 머리글, 합계·소계, 이월·월계·누계, 전기이월, 계정 블록 머리, 0원, 데이터)를 위치 조건과 함께 하고
  유형별 건수를 남긴다. 합계 키워드는 계정 열에서 찾지 않는다(감가상각누계액, 이월이익잉여금 오인 방지).
  채움형 전표(첫 줄에만 일자·번호)는 위 값을 아래로 채운다(flags filled). 번호가 빈 줄을 버리지 않는다.
  전표키는 (번호), (일자, 번호), (기간, 번호), (일자, 전표종류, 번호) 중 차대가 모두 맞고 가장 잘게 나누는 것을 쓴다.
검증(gates): L01 전표별 차대, L02 파일 합계 줄, L03 원장 잔액 재계산, L06 행 수 보존, L08 금액·날짜 변환, L09 기간 밖 일자(INFO)
"""
import re
from collections import OrderedDict, defaultdict

from . import header as H
from .common import to_num, parse_date, code_str, split_account, norm_account, norm_party, brn_of, col_letter
from .schema import JournalLine
from .source import (prepare, kind_of, label, file_id, TOTAL_RE, GRAND_RE, OPEN_RE, CARRY_RE, cell_key, bracketed)

CLOSING_RE = re.compile(r'손익대체|집합손익|결산대체|손익계정대체|本年利润|损益结转|期末结转')
FX_MEMO = re.compile(r'(USD|EUR|JPY|CNY|GBP|HKD|VND|\$|€|¥|£)\s*([\d,]+(?:\.\d+)?)\s*[*xX×]\s*@?\s*([\d,]+(?:\.\d+)?)')
FX_SYM = {'$': 'USD', '€': 'EUR', '¥': 'JPY', '£': 'GBP'}
NON_ACCOUNT = ('acct_name', 'acct_code', 'sub_acct')


class JournalResult:
    def __init__(self, src):
        self.src = src
        self.label = label(src)
        self.status = 'ok'               # ok / question / error
        self.error = ''
        self.kind = None
        self.sheet = None
        self.header = None
        self.lines = []
        self.counts = OrderedDict((k, 0) for k in ('원본', '데이터', '공백', '반복머리글', '합계', '이월·월계·누계', '전기이월', '계정머리', '0원'))
        self.gates = []
        self.questions = []
        self.openings = {}               # (계정코드, 계정명) -> dict(dr, cr, bal, row)
        self.accounts = OrderedDict()    # 원장: (계정코드, 계정명) -> dict(방향, 기초, 기말, 차, 대)
        self.voucher_key = None
        self.n_vouchers = 0
        self.unbalanced = []
        self.file_totals = None
        self.fail_rows = defaultdict(list)

    def gate(self, code, name, ok, detail='', info=False):
        self.gates.append(dict(코드=code, 내용=name, 결과=('INFO' if info else ('PASS' if ok else 'FAIL')), 상세=detail))

    @property
    def failed(self):
        return [g for g in self.gates if g['결과'] == 'FAIL']

    def summary(self):
        return dict(자료=self.label, 회사=self.src.get('회사'), 종류=self.kind, 시트=self.sheet, 상태=self.status, 오류=self.error,
                    머리글=self.header.as_dict() if self.header else None, 행분류=dict(self.counts), 줄수=len(self.lines),
                    전표키=self.voucher_key, 전표수=self.n_vouchers, 차대불일치=self.unbalanced[:10], 검증=self.gates,
                    원장계정={f'{k[0]} {k[1]}'.strip(): v for k, v in self.accounts.items()})


def _v(r, j):
    return r[j] if (j is not None and j < len(r)) else None


def _blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def _block_account(r, cols):
    """원장 계정 블록 머리 줄: 금액·일자가 비고 계정 문구만 있는 줄."""
    vals = [v for v in r if not _blank(v)]
    if not vals or len(vals) > 3:
        return None
    for f in ('debit', 'credit', 'balance', 'amount_signed', 'date'):
        if not _blank(_v(r, cols.get(f))):
            return None
    s = str(vals[0]).strip()
    m = re.match(r'^(?:계정(?:과목)?\s*[:：]\s*)?(\[?\s*\d{3,7}\s*\]?\s*\S.*|[가-힣A-Za-z].*)$', s)
    if not m or TOTAL_RE.match(cell_key(s)) or OPEN_RE.match(cell_key(s)) or CARRY_RE.match(cell_key(s)):
        return None
    code, name, _ = split_account(m.group(1))
    if not code and len(vals) == 2 and re.fullmatch(r'\d{3,7}', str(vals[0]).strip()):
        code, name = str(vals[0]).strip(), str(vals[1]).strip()
    if not name or not re.search(r'[가-힣A-Za-z一-鿿]', name):
        return None
    return code, name


def parse_journal(src, tmp=None, specs=None, period=None, prepared=None):
    res = JournalResult(src)
    try:
        book, preps = prepared or prepare(src, tmp, specs)
    except Exception as e:                       # 열기·변환 실패
        res.status, res.error, res.detail = 'error', '파일을 열지 못함(파일 형식이나 암호를 확인해 주시겠어요?)', f'{type(e).__name__} {str(e)[:120]}'
        return res
    if not preps:
        res.status = 'question'
        res.questions = [dict(자료=res.label, 머리=f'회계사님, {res.label} 분개장에서 머리글 줄을 찾지 못했습니다.',
                              항목=[dict(번호=1, 필드='머리행', 후보=[], 추정=None,
                                       문구='머리글(전표일자, 계정과목, 차변, 대변 같은 제목)이 몇 번째 줄에 있는지 알려 주시겠어요?')],
                              끝='답을 주시면 이 양식으로 기억해 두고 다음부터는 묻지 않겠습니다.')]
        book.close()
        return res
    p = preps[0]
    h = p.header
    res.header, res.sheet = h, p.sheet
    kind = kind_of(src) or p.kind
    if kind not in ('journal', 'ledger'):
        kind = 'ledger' if 'balance' in h.cols else 'journal'
    res.kind = kind
    cols = h.cols
    acct_block = 'acct_name' not in cols and 'acct_code' not in cols
    if kind == 'journal' and acct_block:
        miss = H.missing_required(h, kind)
    else:
        miss = H.missing_required(h, kind, account_block=acct_block)
    if kind == 'journal' and ('voucher_no',) in miss and 'date' in cols and not src.get('전표번호없음'):
        pass                                     # 번호 없는 분개장: 여쭙는다
    if miss or h.ambiguous:
        res.status = 'question'
        res.questions = H.questions(res.label, kind, h, p.sample(), miss)
        book.close()
        return res

    unit = h.meta.get('unit') or 1
    if unit != 1:
        res.gate('L00', '단위 환산', True, f'머리글 위 단위 표시로 금액에 {unit:,} 을 곱함', info=True)
    hdr_keys = [cell_key(x).lower() for x in h.labels]
    year_hint = None
    if period and period.get('끝'):
        year_hint = period['끝'].year
    mapped = set(cols.values())
    extra_cols = [(j, lab) for j, lab in enumerate(h.labels) if j not in mapped and lab]
    company = src.get('회사') or ''
    sid = file_id(src)
    cur = dict(date=None, voucher=None, vtype=None, acct=None, party=None)
    last_total = None
    amt_fail = date_fail = 0
    led_rows = defaultdict(list)     # 원장 잔액 재계산용: 계정 -> [(dr, cr, bal)]
    led_order = []
    start = h.row + h.rows_used
    seen_dates = []
    for i, r in enumerate(p.book.rows(p.sheet)):
        if i < start:
            continue
        rowno = i + 1
        res.counts['원본'] += 1
        cells = {f: _v(r, j) for f, j in cols.items()}
        if all(_blank(v) for v in cells.values()):
            if acct_block and any(not _blank(v) for v in r):
                ba = _block_account(r, cols)
                if ba:
                    cur['acct'] = ba
                    res.counts['계정머리'] += 1
                    continue
            res.counts['공백'] += 1
            continue
        keys = [cell_key(v).lower() for v in r]
        if sum(1 for a, b in zip(keys, hdr_keys) if a and a == b) >= max(2, int(0.6 * sum(1 for x in hdr_keys if x))):
            res.counts['반복머리글'] += 1
            continue
        if acct_block:
            ba = _block_account(r, cols)
            if ba:
                cur['acct'] = ba
                res.counts['계정머리'] += 1
                continue
        date_blank = _blank(cells.get('date')) and _blank(cells.get('day'))
        acct_blank = all(_blank(cells.get(f)) for f in ('acct_name', 'acct_code'))
        kind_row = None
        for f, v in cells.items():
            if f in NON_ACCOUNT or _blank(v) or not isinstance(v, str):
                continue
            k = cell_key(v)
            if OPEN_RE.match(k) and (date_blank or bracketed(v)):
                kind_row = 'open'
                break
            if TOTAL_RE.match(k) and (acct_blank or date_blank or bracketed(v)):
                kind_row = 'grand' if GRAND_RE.match(k) else 'total'
                break
            if CARRY_RE.match(k) and (date_blank or bracketed(v)):
                kind_row = 'carry'
                break
        dr, ok1 = to_num(cells.get('debit'))
        cr, ok2 = to_num(cells.get('credit'))
        amt, ok3 = to_num(cells.get('amount_signed'))
        bal, ok4 = to_num(cells.get('balance'))
        if kind_row in ('total', 'grand', 'carry'):
            res.counts['합계' if kind_row != 'carry' else '이월·월계·누계'] += 1
            if kind_row == 'grand':
                last_total = (dr * unit, cr * unit, rowno)
            continue
        # 계정
        if acct_block:
            acct = cur['acct']
        else:
            code = code_str(cells.get('acct_code'))
            raw_name = cells.get('acct_name')
            c2, name, pre = split_account(raw_name) if not _blank(raw_name) else ('', '', '')
            code = code or c2
            if not code and not name:
                acct = cur['acct'] if cur['acct'] else None
                filled_acct = acct is not None
            else:
                acct = (code, name)
                filled_acct = False
        if kind_row == 'open':
            res.counts['전기이월'] += 1
            if acct:
                res.openings[acct] = dict(dr=dr * unit, cr=cr * unit, bal=(bal * unit if not _blank(cells.get('balance')) else None),
                                          row=rowno)
                if acct not in led_rows:
                    led_order.append(acct)
                    led_rows[acct] = []
            continue
        if not (ok1 and ok2 and ok3 and ok4):
            amt_fail += 1
            res.fail_rows['금액'].append(rowno)
        flags = set()
        dc = str(cells.get('dc_flag') or '').strip().lower()
        if 'amount_signed' in cols and 'debit' not in cols and 'credit' not in cols:
            if dc in H.DC_VALUES:
                if H.DC_VALUES[dc] == 'D':
                    dr, cr = amt, 0
                else:
                    dr, cr = 0, amt
            elif amt >= 0:
                dr, cr = amt, 0
            else:
                dr, cr = 0, -amt
        elif dc in H.DC_VALUES:
            want = H.DC_VALUES[dc]
            if (want == 'D' and cr and not dr) or (want == 'C' and dr and not cr):
                flags.add('dc_mismatch')
        if dr < 0 and not cr:                      # 음수 차변은 그대로 둔다(역분개). 표시만
            flags.add('negative')
        dr, cr = dr * unit, cr * unit
        if not dr and not cr:
            res.counts['0원'] += 1
            if acct and not _blank(cells.get('balance')):
                if acct not in led_rows:
                    led_order.append(acct)
                    led_rows[acct] = []
                led_rows[acct].append((0, 0, bal * unit))
            continue
        if acct is None:
            amt_fail += 1
            res.fail_rows['계정'].append(rowno)
            res.counts['데이터'] += 1
            continue
        if not acct_block and filled_acct:
            flags.add('filled')
        if not acct_block:
            cur['acct'] = acct
        # 일자
        if 'date' in cols:
            dv = cells.get('date')
            d = parse_date(dv, year_hint)
        elif 'year' in cols:
            d = parse_date(f"{code_str(cells.get('year'))}-{code_str(cells.get('month'))}-{code_str(cells.get('day'))}")
            dv = cells.get('day')
        else:
            d, dv = None, None
        if d is None and _blank(dv) and cur['date'] is not None:
            d = cur['date']
            flags.add('filled')
        elif d is None and ('date' in cols or 'year' in cols):
            date_fail += 1
            res.fail_rows['일자'].append(rowno)
        # 전표번호
        vno = code_str(cells.get('voucher_no')) if 'voucher_no' in cols else ''
        vtype = code_str(cells.get('voucher_type')) if 'voucher_type' in cols else ''
        if 'voucher_no' in cols and not vno:
            vno = cur['voucher'] or ''
            vtype = vtype or (cur['vtype'] or '')
            if vno:
                flags.add('filled')
        if _blank(cells.get('date')) or not vno or (vno != cur['voucher']):
            pass
        cur.update(date=d or cur['date'], voucher=vno or cur['voucher'], vtype=vtype or cur['vtype'])
        # 계정명 분해(계정 - 보조 - 거래처)
        code, name = acct
        sub = code_str(cells.get('sub_acct')) if 'sub_acct' in cols else ''
        parts = re.split(r'\s+-\s+|\s*/\s*(?=\S)', name) if (' - ' in name) else [name]
        if len(parts) > 1:
            name, sub = parts[0].strip(), ' - '.join(x.strip() for x in parts[1:])
        pname = str(cells.get('party_name') or '').strip()
        if not pname and sub and 'party_name' not in cols:
            pname = sub.split(' - ')[-1].strip()
            flags.add('party_from_sub')
        bkind, brn = brn_of(cells.get('party_brn'))
        memo = str(cells.get('memo') or '').strip()
        memo2 = str(cells.get('memo2') or '').strip()
        cur_ccy = str(cells.get('currency') or '').strip()
        fx_rate = to_num(cells.get('fx_rate'))[0] if 'fx_rate' in cols and not _blank(cells.get('fx_rate')) else None
        fc_amt = to_num(cells.get('fc_amount'))[0] if 'fc_amount' in cols and not _blank(cells.get('fc_amount')) else None
        if fc_amt is None:
            m = FX_MEMO.search(memo) or FX_MEMO.search(memo2)
            if m:
                cur_ccy = FX_SYM.get(m.group(1), m.group(1))
                fc_amt, fx_rate = to_num(m.group(2))[0], to_num(m.group(3))[0]
                flags.add('fx_from_memo')
        if CLOSING_RE.search(memo) or '결산' in vtype:
            flags.add('closing')
        if 'cancel' in cols and not _blank(cells.get('cancel')):
            flags.add('cancelled')
        mg = {}
        for j, lab in extra_cols:
            v = _v(r, j)
            if not _blank(v):
                mg[lab] = v if isinstance(v, (int, str)) else str(v)
        ln = JournalLine(company=company, src_id=sid, src_sheet=p.sheet, src_row=rowno, src_kind=kind, date=d, voucher_no=vno,
                         voucher_type=vtype, acct_code=code, acct_name=name, acct_norm=norm_account(name), sub_acct=sub,
                         debit=dr, credit=cr, currency=cur_ccy, fx_rate=fx_rate, fc_amount=fc_amt,
                         party_code=code_str(cells.get('party_code')), party_name=pname, party_norm=norm_party(pname),
                         party_brn=brn if bkind in ('brn', 'personal') else '', memo=memo, memo2=memo2,
                         dept=str(cells.get('dept') or '').strip(), project=str(cells.get('project') or '').strip(), mgmt=mg, flags=flags)
        res.lines.append(ln)
        res.counts['데이터'] += 1
        if d:
            seen_dates.append(d)
        if kind == 'ledger':
            if acct not in led_rows:
                led_order.append(acct)
                led_rows[acct] = []
            led_rows[acct].append((dr, cr, bal * unit if not _blank(cells.get('balance')) else None))
    p.book.close()

    # L06 행 수
    tot = sum(v for k, v in res.counts.items() if k != '원본')
    res.gate('L06', '원본 행 수 = 데이터 + 제외 행', tot == res.counts['원본'], f'원본 {res.counts["원본"]}, 분류 합 {tot}')
    # L08 변환 실패
    nf = amt_fail + date_fail
    det = '; '.join(f'{k} {len(v)}건(행 {", ".join(map(str, v[:5]))})' for k, v in res.fail_rows.items() if v)
    res.gate('L08', '금액·날짜·계정 변환', nf == 0, det)
    # 전표키와 L01
    if kind == 'journal':
        _voucher_keys(res, company)
    else:
        for ln in res.lines:
            ln.voucher_key = f'{company}|{ln.date.isoformat() if ln.date else ""}|{ln.voucher_no}' if ln.voucher_no else ''
    # L02 파일 합계
    sdr = sum(ln.debit for ln in res.lines)
    scr = sum(ln.credit for ln in res.lines)
    totals = None
    if last_total and (last_total[0] or last_total[1]):
        totals = ('하단 합계 줄', last_total[0], last_total[1])
    elif h.meta.get('totals') and len(h.meta['totals']) >= 2:
        t = h.meta['totals']
        totals = ('머리글 위 합계 줄', t[0] * unit, t[1] * unit)
    if totals:
        odr = sum(o['dr'] for o in res.openings.values())
        ocr = sum(o['cr'] for o in res.openings.values())
        ok = (totals[1] == sdr and totals[2] == scr) or (totals[1] == sdr + odr and totals[2] == scr + ocr)
        res.file_totals = dict(위치=totals[0], 차변=totals[1], 대변=totals[2])
        res.gate('L02', '파싱 합계 = 파일 합계 줄', ok, f'{totals[0]} 차변 {totals[1]:,} 대변 {totals[2]:,}, 읽은 합 차변 {sdr:,} 대변 {scr:,}')
    # L03 원장 잔액 재계산
    if kind == 'ledger':
        _ledger_check(res, led_order, led_rows)
    # L09 기간
    if period and seen_dates:
        a, b = period.get('시작'), period.get('끝')
        out = sum(1 for d in seen_dates if (a and d < a) or (b and d > b))
        res.gate('L09', '기간 밖 일자', True, f'{out}줄', info=True)
    if res.failed:
        res.status = 'fail' if res.status == 'ok' else res.status
    return res


def _voucher_keys(res, company):
    lines = res.lines
    if not lines:
        res.gate('L01', '전표별 차대 일치', True, '전표 없음')
        return
    has_type = any(ln.voucher_type for ln in lines)
    cands = [('번호', lambda ln: (ln.voucher_no,)),
             ('일자+번호', lambda ln: (ln.date, ln.voucher_no)),
             ('기간+번호', lambda ln: (ln.period, ln.voucher_no))]
    if has_type:
        cands.append(('일자+종류+번호', lambda ln: (ln.date, ln.voucher_type, ln.voucher_no)))
    stats = []
    for name, fn in cands:
        net = defaultdict(int)
        for ln in lines:
            net[fn(ln)] += ln.debit - ln.credit
        bad = [k for k, v in net.items() if v != 0]
        stats.append((name, fn, len(net), len(bad), bad))
    zero = [s for s in stats if s[3] == 0]
    if zero:
        best = max(zero, key=lambda s: (s[2], -[c[0] for c in cands].index(s[0])))
    else:
        best = min(stats, key=lambda s: (s[3], [c[0] for c in cands].index(s[0])))
    name, fn, n, nbad, bad = best
    res.voucher_key, res.n_vouchers = name, n
    seq = defaultdict(int)
    for ln in lines:
        k = fn(ln)
        seq[k] += 1
        ln.line_no = seq[k]
        ln.voucher_key = f'{company}|' + '|'.join('' if x is None else (x.isoformat() if hasattr(x, 'isoformat') else str(x)) for x in k)
    if nbad:
        badset = set(bad)
        rows = defaultdict(list)
        nets = defaultdict(int)
        for ln in lines:
            k = fn(ln)
            if k in badset:
                rows[k].append(ln.src_row)
                nets[k] += ln.debit - ln.credit
        res.unbalanced = [dict(전표=' '.join('' if x is None else str(x) for x in k), 행=rows[k][:20], 차이=nets[k]) for k in bad[:50]]
        ex = res.unbalanced[:3]
        res.questions.append(dict(자료=res.label, 머리=f'회계사님, {res.label} 분개장에서 차변과 대변이 맞지 않는 전표가 {nbad}건 있습니다.',
                                  항목=[dict(번호=1, 필드='전표키', 후보=[c[0] for c in cands], 추정=name,
                                           문구='예를 들어 ' + ', '.join(f'{e["행"][0]}행' for e in ex)
                                                + ' 전표가 맞지 않습니다. 전표를 묶는 기준(번호만, 일자와 번호)을 알려 주시거나 원본을 한 번 확인해 주시겠어요?')],
                                  끝='확인해 주시면 그 기준으로 다시 읽겠습니다.'))
    res.gate('L01', '전표별 차대 일치', nbad == 0, f'전표키 {name}, 전표 {n}건, 불일치 {nbad}건')


def _ledger_check(res, order, rows):
    bad = []
    for acct in order:
        seq = rows.get(acct, [])
        op = res.openings.get(acct)
        tdr = sum(x[0] for x in seq)
        tcr = sum(x[1] for x in seq)
        has_bal = any(x[2] is not None for x in seq) or (op and op.get('bal') is not None)
        pick = None
        dirs = (-1, 1) if (op is not None and (op.get('cr') or 0) > (op.get('dr') or 0)) else (1, -1)
        for d in dirs:
            if op is not None:
                ob = op['bal'] if op.get('bal') is not None else d * (op['dr'] - op['cr'])
            else:
                first = next(((i, x) for i, x in enumerate(seq) if x[2] is not None), None)
                if first is None:
                    ob = 0
                else:
                    i0, x0 = first
                    ob = x0[2] - d * sum(y[0] - y[1] for y in seq[:i0 + 1])
            run, miss = ob, 0
            for x in seq:
                run += d * (x[0] - x[1])
                if x[2] is not None and x[2] != run:
                    miss += 1
            if miss == 0:
                # 전기이월 줄 없이 두 방향이 모두 맞으면(한 줄뿐인 계정 등) 기초가 작은 쪽(보통 0)을 고른다
                if pick is None or len(pick) == 4 or (op is None and abs(ob) < abs(pick[1])):
                    pick = (d, ob, run)
                if op is not None:
                    break
                continue
            if pick is None or (isinstance(pick, tuple) and len(pick) == 4 and miss < pick[3]):
                pick = (d, ob, run, miss)
        d, ob, run = pick[0], pick[1], pick[2]
        miss = pick[3] if len(pick) == 4 else 0
        if not has_bal:
            d = 1
            ob = (op['dr'] - op['cr']) if op else 0
            run = ob + (tdr - tcr)
        res.accounts[acct] = dict(방향='차' if d == 1 else '대', 기초=d * ob, 차변=tdr, 대변=tcr, 기말=d * run,
                                  잔액열='있음' if has_bal else '없음', 불일치=miss)
        if miss:
            bad.append(f'{acct[0]} {acct[1]}'.strip() + f' {miss}줄')
    res.gate('L03', '원장 잔액 재계산(기초 + 누적 차대 = 잔액 열)', not bad, '; '.join(bad[:10]))
