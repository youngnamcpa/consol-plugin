# -*- coding: utf-8 -*-
"""엑셀 렌더 (하우스스타일: 나눔바른고딕 11, 머리행 검정·흰 굵은 글씨, #,##0;[Red](#,##0);-, yyyy-mm-dd, 눈금선 끔).

엔진 결과 JSON 만 읽는다. 계산하지 않는다. 금액은 엔진 값(산출 = 하늘, 키인 원천 = 노랑)이고,
합계·연결·대차 검증은 엑셀 수식으로 다시 건다. 렌더 게이트(render_check.py)는 이 수식의 재계산 값이 엔진 값과 같은지 본다.

시트 순서: 산출물(공시), 작업(_working), 근거, 원천
- 연결정산표는 기간별 재무상태표·손익계산서 시트. 계층 소계(총계, 표시구분, 공시과목, 계정), 자연 부호 잔액과 구획별 연결 수식,
  조정 유형 5쌍(투자자본상계, 내부거래, 미실현손익, 비지배지분, 기타조정)과 조정 계, 전기 연결과 증감. 회사 열은 그룹으로 접는다.
- K-IFRS 공시표는 번호 없이 들여쓰기, 일반기업회계기준 공시표는 Ⅰ. (1) 1. 번호와 기간별 내역·합계 2열.
- 공시 재무상태표·손익계산서·현금흐름표 오른쪽 인쇄 영역 밖 `차이` 열에 정산표 대사 수식.
"""
import json
import re

import openpyxl
import consol_policy
from consol_common import roman, r0, months_between, amort_months, TECH_DISPOSAL as TECH, IC_DIFF_BS
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL


def _hist_d(label):
    """자본 환율 이력 행의 연도 또는 일자 칸을 날짜로(엔진 consol_entries._hist_date 와 같은 규칙)."""
    import datetime as dt_
    t = '' if label is None else str(label).strip()
    mm = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', t)
    if mm:
        try:
            return dt_.date(int(mm.group(1)), int(mm.group(2)), int(mm.group(3)))
        except ValueError:
            return None
    ys = re.findall(r'(?<!\d)(\d{4})(?!\d)', t)
    return dt_.date(int(ys[-1]), 12, 31) if ys else None

FONT = '나눔바른고딕'
NUM = '#,##0;[Red](#,##0);-'
RATE = '#,##0.0000'
PCT = '0.00%'
F_HDR = PatternFill('solid', fgColor='FF000000')
F_KEY = PatternFill('solid', fgColor='FFFFF2CC')
F_CALC = PatternFill('solid', fgColor='FFDDEBF7')
F_CHK = PatternFill('solid', fgColor='FFFFFF00')
F_PASS = PatternFill('solid', fgColor='FFC6EFCE')
F_FAIL = PatternFill('solid', fgColor='FFFF0000')
F_REVIEW = PatternFill('solid', fgColor='FFFFEB9C')
F_INFO = PatternFill('solid', fgColor='FFBDD7EE')
F_WARN = PatternFill('solid', fgColor='FFF4B084')
THIN = Side(style='thin', color='FFBFBFBF')
HAIR = Side(style='hair', color='FFBFBFBF')
BLK = Side(style='thin', color='FF000000')
DBL = Side(style='double', color='FF000000')
GRAY = 'FF808080'
PNAMES = ['당기', '전기', '전전기']
SIGN = {'자산': 1, '비용': 1, '부채': -1, '자본-기타': -1, '자본-이익잉여금': -1, '자본-OCI누계': -1, '수익': -1}
SEC_ORDER = {'개시': 0, '취득시점': 1, '당기': 2, '처분': 3}
SEC_NAME = {'개시': '개시(전기말 누적 이월)', '취득시점': '취득시점 투자와 자본 상계', '당기': '당기', '처분': '처분'}
LEVEL_FILL = {'PASS': F_PASS, 'FAIL': F_FAIL, 'REVIEW': F_REVIEW, 'INFO': F_INFO, 'WARNING': F_WARN}
ADJ_TYPES = ['투자자본상계', '내부거래', '미실현손익', '비지배지분', '기타조정']
ADJ_OTHER = ('환산', '지분법', '지분법환원', '지분법자본변동', '외부차이이연법인세', '수기조정', '이익잉여금대체', '자본변동표')
PL_ALIAS = {'지분법이익': '지분법손익', '지분법손실': '지분법손익'}
NCI_TAG = {'NI': '당기순이익', 'OCI': '기타포괄손익', 'DIV': '배당', 'EQTX': '지배력 유지 지분변동', 'DISP': '연결범위 변동', 'OPEN': '기초'}
CE_KIND = {'배당': '배당', '환산': '기타포괄손익', '지분변동': '지배력 유지 지분변동', '추가취득': '지배력 유지 지분변동',
           '일부처분': '지배력 유지 지분변동', '자기주식취득': '지배력 유지 지분변동', '자기주식처분': '지배력 유지 지분변동',
           '지분거래': '지배력 유지 지분변동', '처분': '연결범위 변동', '종속기업처분손익': '연결범위 변동'}


def adj_type(kind):
    """조정분개 종류(엔진 kind)를 정산표 조정 유형 열 5개 중 하나로."""
    k = kind or ''
    if '미실현' in k:
        return '미실현손익'
    if k in ('내부거래', '배당', 'CF내부거래') or '내부' in k:
        return '내부거래'
    if k == '비지배지분':
        return '비지배지분'
    if k in ADJ_OTHER or '환산' in k or '지분법' in k or '법인세' in k or '수기' in k:
        return '기타조정'
    return '투자자본상계'


class W:
    """셀 쓰기 도우미 + 렌더 게이트용 기대값 목록."""

    def __init__(self, ws, expect, plain=False):
        """plain = 공시 시트: 숫자 칸 채우기(키인·산출 색) 없이 흰 바탕."""
        self.ws = ws
        self.expect = expect
        self.plain = plain
        ws.sheet_view.showGridLines = False

    def put(self, r, c, v=None, *, num=False, rate=False, pct=False, date=False, hdr=False, bold=False, fill=None,
            wrap=False, border=None, color=None, exp=None, align=None, indent=0, cat=None, val=None):
        if self.plain and fill in (F_CALC, F_KEY):
            fill = None
        cell = self.ws.cell(r, c)
        if v is not None:
            if isinstance(v, float) and v.is_integer():
                v = int(v)
            cell.value = v
        cell.font = Font(name=FONT, size=11, bold=bold or hdr, color='FFFFFFFF' if hdr else color)
        if hdr:
            cell.fill = F_HDR
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        elif fill is not None:
            cell.fill = fill
        if not hdr and (wrap or align or indent):
            cell.alignment = Alignment(wrap_text=wrap, horizontal=align or ('left' if indent else None),
                                       vertical='top' if wrap else 'center', indent=indent)
        if num:
            cell.number_format = NUM
        if rate:
            cell.number_format = RATE
        if pct:
            cell.number_format = PCT
        if date:
            cell.number_format = 'yyyy-mm-dd'
        if isinstance(border, Border):
            cell.border = border
        if exp is not None:
            self.expect.append((self.ws.title, cell.coordinate, exp))
        bk = _BK
        if bk is not None:
            key = (self.ws.title, cell.coordinate)
            cv = cell.value
            if isinstance(cv, (int, float)) and not isinstance(cv, bool):
                bk.val[key] = cv
                if self.ws.title not in bk.src:
                    bk.cat[key] = cat or bk.cat.get(key) or '미분류'
            else:
                bk.cat.pop(key, None)
                if isinstance(cv, str) and cv.startswith('='):
                    if val is not None:
                        bk.val[key] = val
                    elif exp is not None:
                        bk.val[key] = exp
        return cell

    def widths(self, ws_widths):
        for c, w in ws_widths.items():
            self.ws.column_dimensions[c].width = w


def _sum(col, a, b):
    """열 col 의 a~b 행 합계식. 빈 구간(b < a)은 0 (머리행·자기 셀을 범위에 넣어 순환 참조가 되지 않게)."""
    return f'SUM({col}{a}:{col}{b})' if b >= a else '0'


def _plus(col, rows):
    """행 목록 합계식: 연속이면 SUM 범위, 아니면 덧셈. 빈 목록은 0."""
    rows = list(rows)
    if not rows:
        return '0'
    if rows == list(range(rows[0], rows[0] + len(rows))) and len(rows) > 2:
        return f'SUM({col}{rows[0]}:{col}{rows[-1]})'
    return '+'.join(f'{col}{x}' for x in rows)


def _suffix(R):
    ys = [p['fy'][4:] for p in R['periods']]
    ys = list(dict.fromkeys(ys))
    return f'FY{ys[0]}' if len(ys) == 1 else f'FY{ys[0]}-{ys[-1]}'


def _short(P, Ps):
    """기간 시트 접미: FY26. 같은 회계연도 기간이 둘 이상이면 연월(2606)."""
    s = f"FY{P['fy'][-2:]}"
    if sum(1 for Q in Ps if f"FY{Q['fy'][-2:]}" == s) > 1:
        s = P['date'][2:4] + P['date'][5:7]
    return s


def _pnames(Ps):
    """기간 표시명(당기, 전기, 전전기). 기수는 입력에 없으므로 쓰지 않는다. 넷째 기간부터는 기간 라벨."""
    n = len(Ps)
    return {i: (PNAMES[n - 1 - i] if n - 1 - i < len(PNAMES) else P['label']) for i, P in enumerate(Ps)}


class DC:
    """공시 시트 열 배치. K-IFRS: 과목 | 주석 | 당기 | 전기 ... 일반기업회계기준(two): 기간마다 내역·합계 2열."""

    def __init__(self, Ps, two):
        self.n = len(Ps)
        self.two = two
        self.w = 2 if two else 1
        self.ncol = 2 + self.n * self.w

    def d(self, i):
        """내역 열(K-IFRS 는 기간 열)."""
        return 3 + self.w * (self.n - 1 - i)

    def t(self, i):
        """합계 열(K-IFRS 는 기간 열)."""
        return self.d(i) + self.w - 1

    def oc(self, i):
        """인쇄 영역 밖 정산표 대사 열."""
        return self.ncol + 2 + (self.n - 1 - i)


def _dw(s):
    """글자 표시 폭(엑셀 열 너비 단위 근사): 한글·전각 2, 그 밖 1.1."""
    return sum(2 if ord(ch) > 0x2E80 else 1.1 for ch in str(s))


def _lab(label):
    """양식 라벨의 앞 공백을 셀 들여쓰기로: (본문, 들여쓰기 단계)."""
    s = str(label)
    return s.strip(), (len(s) - len(s.lstrip())) // 2


def _disc_head(w, title, Ps, meta, flow, ncol, dc=None):
    """공시 양식 머리말: 1행 재무제표명(가운데), 기간 줄(당기부터), 회사명(왼쪽)과 단위(오른쪽), 열 머리행(dc 가 있을 때).
    반환: 마지막 머리행 번호(dc 없으면 회사명 행)."""
    pn = _pnames(Ps)
    ws = w.ws
    w.put(1, 1, title, bold=True, align='center')
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    r = 2
    for i in reversed(range(len(Ps))):
        P = Ps[i]
        txt = f'{pn[i]} {P["fy_start"]}부터 {P["date"]}까지' if flow else f'{pn[i]} {P["date"]} 현재'
        w.put(r, 1, txt, align='center')
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        r += 1
    w.put(r, 1, meta['name'])
    w.put(r, ncol, '(단위: 원)', align='right')
    if dc is None:
        return r
    r += 1
    if dc.two:
        for c, h in ((1, '과목'), (2, '주석')):
            w.put(r, c, h, hdr=True)
            w.put(r + 1, c, None, hdr=True)
            ws.merge_cells(start_row=r, start_column=c, end_row=r + 1, end_column=c)
        for i in range(len(Ps)):
            w.put(r, dc.d(i), pn[i], hdr=True)
            w.put(r, dc.t(i), None, hdr=True)
            ws.merge_cells(start_row=r, start_column=dc.d(i), end_row=r, end_column=dc.t(i))
            w.put(r + 1, dc.d(i), '내역', hdr=True)
            w.put(r + 1, dc.t(i), '합계', hdr=True)
        return r + 1
    w.put(r, 1, '과목', hdr=True)
    w.put(r, 2, '주석', hdr=True)
    for i in range(len(Ps)):
        w.put(r, dc.t(i), pn[i], hdr=True)
    return r


def _rule(ws, r, c1, c2, top=True, dbl=False):
    """합계·소계 행 선: 위 가는 실선, 총계는 아래 이중선."""
    for c in range(c1, c2 + 1):
        ws.cell(r, c).border = Border(top=BLK if top else None, bottom=DBL if dbl else None)


def _disc_widths(w, dc, H, label_min=30):
    """공시 시트 열 폭: 과목 열은 본문 글자 폭(들여쓰기 포함), 주석 열 좁게, 기간 열 18~20."""
    ws = w.ws
    need = [label_min]
    for c in ws['A'][H:]:
        if isinstance(c.value, str):
            need.append(_dw(c.value) + 2 * (c.alignment.indent or 0))
    ws.column_dimensions['A'].width = min(max(need) + 2, 70)
    ws.column_dimensions['B'].width = 6
    for i in range(dc.n):
        for c in {dc.d(i), dc.t(i)}:
            ws.column_dimensions[CL(c)].width = 18 if dc.two else 20
    ws.freeze_panes = f'A{H + 1}'


def _fit_header_widths(ws):
    """검은 머리행 글자가 두 줄로 깨지지 않게 열 폭을 넓힌다(병합 셀 제외, 상한 40)."""
    merged = set()
    for rg in ws.merged_cells.ranges:
        for row in ws.iter_rows(min_row=rg.min_row, max_row=rg.max_row, min_col=rg.min_col, max_col=rg.max_col):
            for c in row:
                merged.add(c.coordinate)
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.fill is not None and c.fill.fgColor is not None \
                    and c.fill.fill_type == 'solid' and c.fill.fgColor.rgb == 'FF000000' and c.coordinate not in merged:
                need = min(_dw(c.value) + 3, 40)
                cur = ws.column_dimensions[c.column_letter].width or 8.43
                if need > cur:
                    ws.column_dimensions[c.column_letter].width = need


def _print_setup(ws, title_rows=None, last_col=None):
    """인쇄: 열 많으면 가로, 너비 1페이지(높이 자유), 머리행 반복, 좁은 여백. last_col 이 있으면 인쇄 영역을 그 열까지."""
    from openpyxl.worksheet.page import PageMargins
    ncol = last_col or ws.max_column
    wide = sum((ws.column_dimensions[CL(c)].width or 8.43) for c in range(1, ncol + 1)
               if not ws.column_dimensions[CL(c)].hidden)
    vis = sum(1 for c in range(1, ncol + 1) if not ws.column_dimensions[CL(c)].hidden)
    ws.page_setup.orientation = 'landscape' if (vis > 6 or wide > 100) else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.5, bottom=0.5, header=0.2, footer=0.2)
    ws.print_options.horizontalCentered = True
    if last_col:
        ws.print_area = f'A1:{CL(last_col)}{ws.max_row}'
    if title_rows is None:
        for row in ws.iter_rows(max_row=min(ws.max_row, 30)):
            if any(c.fill is not None and c.fill.fill_type == 'solid' and c.fill.fgColor.rgb == 'FF000000' and c.value for c in row):
                title_rows = (row[0].row, row[0].row)
                break
    if title_rows:
        ws.print_title_rows = f'{title_rows[0]}:{title_rows[1]}'


# ====================================================================== 연결정산표 배치
def _mk(label, s, kind='grp', **kw):
    return dict(label=label, s=s, kind=kind, kids=[], **kw)


def _sub(par, label, s):
    for k in par['kids']:
        if k['kind'] == 'grp' and k['label'] == label and 'disc' not in k:
            return k
    n = _mk(label, s)
    par['kids'].append(n)
    return n


def _collapse(n):
    """계정이 하나뿐인 공시과목 행은 계정 행과 합친다(과목 열에 공시과목, 계정과목 열에 계정)."""
    for i, k in enumerate(n['kids']):
        if k['kind'] == 'grp':
            _collapse(k)
            if k.get('disc') and len(k['kids']) == 1 and k['kids'][0]['kind'] == 'leaf':
                n['kids'][i] = dict(k['kids'][0], label=k['label'], disc=k['disc'], shown=True)


def _merge_same(n):
    """구분 아래 같은 이름의 공시과목 하나뿐이면 구분 줄과 합친다(재고자산 > 재고자산)."""
    for i, k in enumerate(n['kids']):
        if k['kind'] == 'grp':
            _merge_same(k)
            if 'disc' not in k and len(k['kids']) == 1 and k['kids'][0].get('disc') == k['label']:
                n['kids'][i] = k['kids'][0]


def _flat(nodes, lvl, out):
    for n in nodes:
        n['lvl'] = lvl
        out.append(n)
        if n['kind'] == 'grp':
            _flat(n['kids'], lvl + 1, out)


def _wk_layout(meta, form, Ps, fixed):
    """연결정산표 행 배치(모든 기간 공통). 반환 dict(BS=[행], PL=[행]). 행 = 노드 dict(r, lvl, kind, s, ...) 또는 None(빈 행)."""
    from consol_fs import PL_ORDER, PL_EXPENSE
    acc, A = meta['acc'], meta['A']
    aidx = {a: i for i, a in enumerate(meta['acc_order'])}
    accts = [a for a in meta['acc_order'] if any(a in P['cons'] or any(a in t['krw'] for t in P['tr'].values()) for P in Ps)]
    dord = lambda d: meta['disc_cls'].get(d, {}).get('order') or 999
    nci_d = acc.get(A['NCI'], {}).get('disc')

    def secof(a):
        t = acc[a]['type']
        return '자산' if t == '자산' else '부채' if t == '부채' else '자본' if t.startswith('자본') else None
    # ---- 재무상태표: 총계 > 표시구분(일반기준: 유동자산 > 당좌자산) > 공시과목 > 계정
    gm, par, go = {}, {}, []
    if fixed:
        for P in Ps:
            for g, xs in P['fs']['form']['bs']['leaves'].items():
                for d, _ in xs:
                    gm.setdefault(d, g)
        par = {k: n['key'] for n in form['bs'] if n['type'] == 'sum' for k in n['of']}
        go = [n['key'] for n in form['bs'] if n.get('key')]
    owner = '지배기업지분' if fixed else (form.get('bs_labels') or {}).get('owner', '지배기업 소유주지분').strip()

    def bpath(d, sec):
        if sec == '자본' and d == nci_d:
            return []
        if fixed and d in gm:
            g = gm[d]
            return ([par[g]] if g in par else []) + [g]
        if sec == '자본':
            return [owner]
        c = meta['disc_cls'].get(d, {}).get('cls') or ''
        return [c] if c else []

    def bkey(a):
        d = acc[a]['disc']
        g = gm.get(d)
        return (('자산', '부채', '자본').index(secof(a)), 1 if d == nci_d else 0,
                go.index(g) if g in go else 500, dord(d), aidx[a])
    tops = {sec: _mk(f'{sec}총계', 1 if sec == '자산' else -1, top=sec) for sec in ('자산', '부채', '자본')}

    def place(top, path, d, s):
        cur = top
        for g in path:
            cur = _sub(cur, g, s)
        for k in cur['kids']:
            if k.get('disc') == d:
                return k
        n = _mk(d, s, disc=d)
        cur['kids'].append(n)
        return n
    for a in sorted([a for a in accts if secof(a)], key=bkey):
        sec = secof(a)
        top = tops[sec]
        d = acc[a]['disc']
        dn = place(top, bpath(d, sec), d, top['s'])
        dn['kids'].append(_mk(a, top['s'], 'leaf', acct=a))
    re_d = acc.get(A['RE'], {}).get('disc') or '이익잉여금'
    rn = place(tops['자본'], bpath(re_d, '자본'), re_d, -1)
    rn['kids'].append(_mk('당기순이익', -1, 'ni'))
    for t in tops.values():
        _collapse(t)
        _merge_same(t)
    bs = []
    _flat([tops['자산'], tops['부채'], tops['자본']], 0, bs)
    le = _mk('부채와자본총계', -1, 'le')
    bs += [le, None, _mk('대차차이', 0, 'chk')]
    # ---- 손익계산서: 분류(일반기준 양식 단계) > 공시과목 > 계정
    pm = {}
    if fixed:
        for P in Ps:
            for g, xs in P['fs']['form']['pl']['leaves'].items():
                for d, _ in xs:
                    pm.setdefault(d, g)
        po = [n['key'] for n in form['pl'] if n['type'] == 'leaves']
        pexp = set(form['pl_expense_groups'])
    else:
        for P in Ps:
            for x in P['fs']['pl']:
                pm.setdefault(x['disc'], x['cls'])
        po = list(PL_ORDER)
        pexp = set(PL_EXPENSE)
    ptops = {}
    pl_ac = [a for a in accts if not secof(a)]
    gof = lambda a: pm.get(acc[a]['disc'], acc[a]['disc'])
    pl_ac.sort(key=lambda a: (1 if gof(a) == '법인세비용' else 0, po.index(gof(a)) if gof(a) in po else 50, aidx[a]))
    for a in pl_ac:
        g = gof(a)
        d = acc[a]['disc']
        if g not in ptops:
            s = (1 if g in pexp else -1) if d in pm else (1 if acc[a]['type'] == '비용' else -1)
            ptops[g] = _mk(g, s, top=g)
        top = ptops[g]
        dn = next((k for k in top['kids'] if k.get('disc') == d), None)
        if dn is None:
            dn = _mk(d, top['s'], disc=d)
            top['kids'].append(dn)
        dn['kids'].append(_mk(a, top['s'], 'leaf', acct=a))
    root = dict(kids=list(ptops.values()))
    _collapse(root)
    _merge_same(root)
    pl = []
    _flat(root['kids'], 0, pl)
    ni = _mk('당기순이익', 0, 'pni')
    pl += [ni, None, _mk('순이익차이', 0, 'chk')]
    for rows in (bs, pl):
        r = 6
        for n in rows:
            if n is not None:
                n['r'] = r
            r += 1
    tops_pl = root['kids']
    return dict(BS=bs, PL=pl, tops=tops, le=le, ni=ni, tops_pl=tops_pl)


def _wk_values(L, P, adj):
    """정산표 노드별 기대값 {id: {합산, 조정, 연결, (차, 유형), (대, 유형)}}. 잎은 엔진 값, 그룹은 자식 합."""
    V = {}
    keys = ['합산', '조정', '연결'] + [(x, t) for t in ADJ_TYPES for x in ('차', '대')]

    def ev(n):
        if id(n) in V:
            return V[id(n)]
        if n['kind'] == 'leaf':
            a, s = n['acct'], n['s']
            v = {'합산': s * sum(P['tr'][c]['krw'].get(a, 0) for c in P['scope']), '연결': s * P['cons'].get(a, 0)}
            for t in ADJ_TYPES:
                v[('차', t)], v[('대', t)] = adj.get((a, t), (0, 0))
            v['조정'] = s * sum(v[('차', t)] - v[('대', t)] for t in ADJ_TYPES)
        elif n['kind'] == 'grp':
            v = {k: sum(ev(c)[k] for c in n['kids']) for k in keys}
        elif n['kind'] == 'pni':
            v = {}
            for k in keys:
                if isinstance(k, tuple):
                    v[k] = sum(ev(c)[k] for c in L['tops_pl'])
                else:
                    v[k] = sum(-c['s'] * ev(c)[k] for c in L['tops_pl'])
        elif n['kind'] == 'ni':
            v = dict(ev(L['ni']))
        elif n['kind'] == 'le':
            v = {k: ev(L['tops']['부채'])[k] + ev(L['tops']['자본'])[k] for k in keys}
        else:
            v = {}
        V[id(n)] = v
        return v
    for rows in (L['BS'], L['PL']):
        for n in rows:
            if n is not None and n['kind'] != 'chk':
                ev(n)
    return V


def _wk_cols(P, prev):
    """정산표 열: A 과목, B 계정과목, 회사, 단순합산, 조정 유형 5쌍(차변, 대변), 조정 계, 연결, (전기 연결, 증감)."""
    cm = {}
    c = 3
    for s in P['scope']:
        cm[s] = c
        c += 1
    cm['합산'] = c
    c += 1
    for t in ADJ_TYPES:
        cm[('차', t)], cm[('대', t)] = c, c + 1
        c += 2
    cm['조정'], cm['연결'] = c, c + 1
    c += 2
    if prev:
        cm['전기'], cm['증감'] = c, c + 1
        c += 2
    cm['last'] = c - 1
    return cm



# ====================================================================== 수식 체인 도우미
# 원천 시트(회사별 잔액, 환율, 입력 폴더 시트 사본)만 키인 숫자다. 그 밖 금액은 원천까지 이어지는 수식이고,
# 수식 값은 파이썬으로 다시 계산해 엔진 값과 같을 때만 쓴다. 다르면 엔진 값을 숫자로 두고 범주(미완 목록)를 남긴다.
_BK = None


class Book:
    """렌더 하나의 셀 값 장부: val = (시트, 셀) -> 값(상수는 값, 수식은 엔진 값), cat = 원천 밖 숫자 상수의 범주."""

    def __init__(self):
        self.val = {}
        self.cat = {}
        self.src = set()
        self.tried = {}


_SIMPLE = re.compile(r"^(?:'[^']+'!)?\$?[A-Z]{1,3}\$?\d+$|^\d+(?:\.\d+)?$")


def _num(x):
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return repr(x)


class X:
    """수식 조각(f)과 파이썬 재계산 값(v)."""
    __slots__ = ('f', 'v')

    def __init__(self, f, v):
        self.f, self.v = f, v

    @staticmethod
    def c(x):
        return x if isinstance(x, X) else X(_num(x), x)

    def w(self):
        return self.f if _SIMPLE.match(self.f) else f'({self.f})'

    def __add__(self, o):
        o = X.c(o)
        return X(f'{self.f}+{o.f}', self.v + o.v)

    def __sub__(self, o):
        o = X.c(o)
        return X(f'{self.f}-{o.w()}', self.v - o.v)

    def __mul__(self, o):
        o = X.c(o)
        return X(f'{self.w()}*{o.w()}', self.v * o.v)

    def __truediv__(self, o):
        o = X.c(o)
        return X(f'{self.w()}/{o.w()}', self.v / o.v if o.v else float('nan'))

    def __neg__(self):
        return X(f'-{self.w()}', -self.v)

    def rnd(self):
        return X(f'ROUND({self.f},0)', r0(self.v) if self.v == self.v else self.v)


def xsum(xs):
    xs = [x for x in xs if x is not None]
    if not xs:
        return X('0', 0)
    out = xs[0]
    for x in xs[1:]:
        out = out + x
    return out


def ref(title, r, c, same=None):
    """다른 시트(또는 same 과 같은 시트) 셀 참조. 아직 쓰지 않은 셀이면 값 nan(수식화하지 않음)."""
    key = (title, f'{CL(c)}{r}')
    v = _BK.val.get(key, float('nan'))
    return X(key[1] if title == same else f"'{title}'!{key[1]}", v)


_DBG = __import__('os').environ.get('FDBG')


def fput(w, r, c, x, eng, cat, tol=0.5, blank0=True, **kw):
    """x 의 재계산 값이 엔진 값과 같으면 수식, 다르면 엔진 값 숫자(범주 cat). 엔진 값 0 이고 수식이 없으면 빈칸."""
    t = _BK.tried.setdefault(cat, [0, 0])
    t[0] += 1
    if _DBG and _DBG in cat and not (x is not None and x.v == x.v and abs(x.v - eng) <= tol):
        print('[DBG]', cat, w.ws.title[:14], f'{CL(c)}{r}', 'eng', eng, 'x', None if x is None else (x.v, x.f[:160]))
    if x is not None and x.v == x.v and abs(x.v - eng) <= tol:
        t[1] += 1
        return w.put(r, c, '=' + x.f, exp=eng if tol >= 0.5 else None, val=eng, **kw)
    if blank0 and not eng:
        return w.put(r, c, None, **kw)
    return w.put(r, c, eng, cat=cat, **kw)


def _mb_x(s, e, h):
    """months_between 엑셀식: 시작월은 일자 <= h 면 포함, 종료월은 일자 >= h 면 포함. s, e 는 날짜 수식."""
    return (f'IF({e}<{s},0,MAX(0,(YEAR({e})*12+MONTH({e}))-(YEAR({s})*12+MONTH({s}))-1'
            f'+IF(DAY({s})<={h},1,0)+IF(DAY({e})>={h},1,0)))')


_AMU = ['월']


def _am_x(s, e, h):
    """영업권·공정가치 차액 상각 개월 엑셀식. 설정이 반월이면 1~15일, 16일 이후를 반 달씩 센다(consol_common.amort_months 와 같은 규칙)."""
    if _AMU[0] != '반월':
        return _mb_x(s, e, h)
    ix = lambda d: f'(YEAR({d})*12+MONTH({d})+IF(DAY({d})>15,0.5,0))'
    return f'IF({e}<{s},0,{ix(f"{e}+1")}-{ix(s)})'


def _am_v(s, e, h):
    return amort_months(s, e, h, _AMU[0])


def _date_f(d):
    return f'DATE({d.year},{d.month},{d.day})'


def _inp_rows(inp, fname, sheet):
    """입력 폴더 시트 행(1행 머리 포함, 끝 빈 행 제외). 파일·시트·자료 행이 없으면 []."""
    import os
    if not inp:
        return []
    p = os.path.join(inp, fname)
    if '*' in fname:
        import glob
        ps = sorted(glob.glob(p))
        p = next((q for q in ps if sheet in openpyxl.load_workbook(q, read_only=True).sheetnames), None)
        if p is None:
            return []
    if not os.path.exists(p):
        return []
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            return []
        rows = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    finally:
        wb.close()
    while rows and not any(v not in (None, '') for v in rows[-1]):
        rows.pop()
    return rows if len(rows) > 1 else []


def _src_copy(w, title, rows):
    """입력 시트 그대로 옮긴 원천 시트: 1행 제목, 3행 머리(입력 1행), 4행부터 입력 2행부터(입력 j행 = 시트 j+2행). 숫자는 노랑."""
    w.put(1, 1, title, bold=True)
    for j, h in enumerate(rows[0], 1):
        w.put(3, j, h, hdr=True)
    for i, row in enumerate(rows[1:], 4):
        for j, v in enumerate(row, 1):
            if v in (None, ''):
                continue
            if hasattr(v, 'year'):
                w.put(i, j, v.date() if hasattr(v, 'date') else v, date=True, fill=F_KEY)
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                fv = float(v)
                w.put(i, j, v, num=fv.is_integer(), pct=(not fv.is_integer() and abs(fv) <= 1),
                      rate=(not fv.is_integer() and abs(fv) > 1), fill=F_KEY)
            else:
                w.put(i, j, v)
    for j in range(1, len(rows[0]) + 1):
        w.ws.column_dimensions[CL(j)].width = 14
    w.ws.freeze_panes = 'A4'


def _ival(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


def _fnum(v):
    if isinstance(v, bool) or v in (None, ''):
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _s(v):
    return '' if v is None else str(v).strip()


# ====================================================================== render
SRC_KEYS = ('SRC', 'RT', 'SST', 'SCO', 'SAQ', 'SPPA', 'SCF', 'SICB', 'SICP', 'SUI', 'SDV', 'SCFI', 'SFXH', 'SUP', 'SEQM', 'SEV', 'SASC',
            'SOWN', 'SPF', 'SPFP', 'SCNS', 'SCTG', 'SPPR', 'SGWI', 'SMPA', 'SMAN', 'SOEQ', 'SICA', 'SIBD', 'SILS', 'SIGU', 'SIXD', 'SCAR', 'SCST', 'STAX', 'SPEQ')
INP_SHEETS = (('SST', '00_연결구조.xlsx', '설정', '연결 설정'), ('SCO', '00_연결구조.xlsx', '회사', '회사'),
              ('SAQ', '00_연결구조.xlsx', '취득시 자본', '취득시 자본'), ('SPPA', '03_PPA.xlsx', 'PPA', 'PPA 입력'),
              ('SCF', '01_회사별.xlsx', 'CF', '회사별 현금흐름'), ('SICB', '02_내부거래.xlsx', '채권채무', '내부 채권채무'),
              ('SICP', '02_내부거래.xlsx', '수익비용', '내부 수익비용'), ('SUI', '02_내부거래.xlsx', '미실현_재고', '미실현 재고'),
              ('SDV', '02_내부거래.xlsx', '배당', '배당'), ('SCFI', '02_내부거래.xlsx', 'CF내부거래', 'CF내부거래'),
              ('SUP', '02_내부거래.xlsx', '미실현_유형자산', '미실현 유형자산'), ('SICA', '02_내부거래.xlsx', '내부충당금', '내부충당금'),
              ('SIBD', '02_내부거래.xlsx', '내부사채', '내부사채'), ('SILS', '02_내부거래.xlsx', '내부리스', '내부리스'),
              ('SIGU', '02_내부거래.xlsx', '내부보증', '내부보증'), ('SIXD', '02_내부거래.xlsx', '내부거래차이', '내부거래차이'),
              ('SEQM', '00_연결구조.xlsx', '지분법', '지분법'),
              ('SEV', '00_연결구조.xlsx', '지분변동', '지분변동'), ('SOWN', '00_연결구조.xlsx', '소유관계', '소유관계'),
              ('SASC', '00_연결구조.xlsx', '관계기업', '관계기업'), ('SPF', '00_연결구조.xlsx', '우선주', '우선주'),
              ('SPFP', '00_연결구조.xlsx', '우선주기간', '우선주기간'), ('SCNS', '00_연결구조.xlsx', '취득대가', '취득대가'),
              ('SCTG', '00_연결구조.xlsx', '조건부대가', '조건부대가'), ('SPPR', '03_PPA.xlsx', 'PPA실현', 'PPA실현'),
              ('STAX', '03_PPA.xlsx', '기간별세율', '기간별세율'), ('SPEQ', '00_연결구조.xlsx', '지배기업자본변동', '지배기업자본변동'),
              ('SGWI', '03_PPA.xlsx', '영업권손상', '영업권손상'), ('SMPA', '03_PPA.xlsx', '측정기간조정', '측정기간조정'),
              ('SFXH', '05_환율.xlsx', '자본환율', '자본환율'), ('SMAN', '06_수기조정.xlsx', '수기조정', '수기조정'),
              ('SOEQ', '04_전기연결/*.xlsx', '개시자본', '개시자본'))


def render(result_json, verify_json, out_path, expect_out=None, inp=None):
    """inp: 입력 폴더(있으면 입력 시트를 원천 시트로 옮기고 조정분개 금액을 그 셀까지 수식으로 잇는다)."""
    global _BK
    _BK = Book()
    import datetime as _dt
    R = json.load(open(result_json, encoding='utf-8'))
    V = json.load(open(verify_json, encoding='utf-8')) if verify_json else dict(rows=[])
    meta = R['meta']
    _AMU[0] = meta.get('amort_unit') or '월'
    acc = meta['acc']
    A = meta['A']
    co = meta['co']
    Ps = R['periods']
    nP = len(Ps)
    sfx = _suffix(R)
    expect = []
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    wb._named_styles['Normal'].font = Font(name=FONT, size=11)
    form = consol_policy.form_for_meta(meta)       # 정책이 고른 공시 양식 (정책 없으면 K-IFRS 기본)
    TT = form['titles']
    fixed = form.get('layout') == 'fixed' and all(P['fs'].get('form') for P in Ps)
    pn = _pnames(Ps)
    D_ = lambda s: _dt.date.fromisoformat(s) if s else None
    names = dict(BS=f'공시BS {sfx}', PL=f'공시PL {sfx}', CI=f'공시CI {sfx}', CE=f'공시CE {sfx}', CF=f'공시CF {sfx}')
    for i in reversed(range(nP)):
        names[('WB', i)] = f'1. 연결정산표BS_working {_short(Ps[i], Ps)}'
    for i in reversed(range(nP)):
        names[('WP', i)] = f'2. 연결정산표PL_working {_short(Ps[i], Ps)}'
    names.update(CFW=f'3. 현금흐름_working {sfx}', AJ=f'4. 연결조정분개 {sfx}', FX=f'5. 환산_working {sfx}',
                 NCI=f'6. 비지배지분_working {sfx}', DT=f'7. 이연법인세_working {sfx}', PPA=f'PPA영업권 {sfx}',
                 CHK=f'검증 {sfx}', REQ=f'재요청 목록 {sfx}', SRC=f'회사별 잔액 {sfx}', RT=f'환율 {sfx}')
    IN = {}
    for key, fn, sht, title in INP_SHEETS:
        rows = _inp_rows(inp, fn, sht)
        if rows:
            IN[key] = rows
            names[key] = f'{title} {sfx}'
    # 전기 이월(04_전기연결 연결이월 JSON): 첫 기간 개시 분개와 기초 상태의 원천
    CAR = None
    if inp and Ps and Ps[0].get('state_src') == '04_전기연결':
        import glob as _gl
        import os as _os
        want = (D_(Ps[0]['fy_start']) - _dt.timedelta(days=1)).isoformat()
        for q_ in sorted(_gl.glob(_os.path.join(inp, '04_전기연결', '*.json'))):
            try:
                j_ = json.load(open(q_, encoding='utf-8'))
            except (OSError, ValueError):
                continue
            if str(j_.get('fy_end')) == want and isinstance(j_.get('state'), dict):
                CAR = j_['state']
                break
    if CAR:
        cl_ = [['회사코드', '분개 종류', '계정과목', '금액', '적요']]
        for s_, x_ in (CAR.get('subs') or {}).items():
            for e_ in x_.get('carry') or []:
                cl_.append([s_, e_.get('kind'), e_.get('acct'), e_.get('amt'), e_.get('memo')])
        st_ = [['항목', '금액']]

        def _flat(pre, v):
            if isinstance(v, dict):
                for k_, v_ in v.items():
                    if pre.startswith('subs|') and pre.count('|') == 1 and k_ == 'carry':
                        continue
                    _flat(f'{pre}|{k_}' if pre else str(k_), v_)
            elif isinstance(v, list):
                for k_, v_ in enumerate(v):
                    _flat(f'{pre}|{k_}', v_)
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                st_.append([pre, v])
        _flat('', {k_: v_ for k_, v_ in CAR.items() if k_ != 'fy_end'})
        if len(cl_) > 1:
            IN['SCAR'] = cl_
            names['SCAR'] = f'전기 이월 분개 {sfx}'
        if len(st_) > 1:
            IN['SCST'] = st_
            names['SCST'] = f'전기 이월 상태 {sfx}'
    sh = {k: wb.create_sheet(v) for k, v in names.items() if k != 'REQ' or R['requests']}
    _BK.src = {names[k] for k in SRC_KEYS if k in names}
    q = lambda k: f"'{names[k]}'"
    title_row = lambda w, t: w.put(1, 1, t, bold=True)
    plabels = [p['label'] for p in Ps]
    dc = DC(Ps, fixed)
    ptitle = {}
    plast = {}
    refs = {}
    RE_, NCI_, CTA_ = A['RE'], A['NCI'], A['CTA']
    is_pl = lambda a: acc.get(a, {}).get('type') in ('수익', '비용')

    def prev_fy(i):
        """기간 i 의 개시가 직전 기간 기말이면 i-1 (같은 실행 안 연속 회계연도), 아니면 None."""
        if i == 0:
            return None
        P, Q = Ps[i], Ps[i - 1]
        return i - 1 if D_(Q['date']) == D_(P['fy_start']) - _dt.timedelta(days=1) else None

    # ================================================================ 원천: 회사별 잔액, 환율, 입력 시트 사본
    w = W(sh['SRC'], expect)
    title_row(w, '회사별 잔액')
    hd = ['회사코드', '계정과목', '공시계정', '계정유형'] + plabels
    for j, h in enumerate(hd, 1):
        w.put(3, j, h, hdr=True)
    BAL = {}          # (회사, 계정, 기간) -> 행. 값 = 정상잔액(부호 x SIGN)
    r = 4
    for c in meta['order']:
        for a in meta['acc_order']:
            vals = [P['tr'][c]['fc'].get(a) if c in P['tr'] else None for P in Ps]
            if not any(vals):
                continue
            t = acc[a]['type']
            w.put(r, 1, c)
            w.put(r, 2, a)
            w.put(r, 3, acc[a]['disc'])
            w.put(r, 4, t)
            for i, v in enumerate(vals):
                w.put(r, 5 + i, SIGN[t] * v if v else 0, num=True, fill=F_KEY)
                BAL[(c, a, i)] = r
            r += 1
    SRCt = names['SRC']
    w.widths({'A': 10, 'B': 30, 'C': 24, 'D': 14})
    for i in range(nP):
        w.ws.column_dimensions[CL(5 + i)].width = 18
    w.ws.freeze_panes = 'E4'

    def bal_x(c, a, i):
        """회사 c 계정 a 기간 i 기능통화 부호 금액(차변 +) 수식."""
        if (c, a, i) not in BAL:
            return None
        x = ref(SRCt, BAL[(c, a, i)], 5 + i)
        return x if SIGN[acc[a]['type']] > 0 else -x
    w = W(sh['RT'], expect)
    title_row(w, '환율')
    for j, h in enumerate(['회사', '통화', '기준일', '기말환율', '평균환율', '개시환율', '취득일 환율'], 1):
        w.put(3, j, h, hdr=True)
    RATE = {}
    r = 4
    for i, P in enumerate(Ps):
        for s in P['scope']:
            if not co[s].get('foreign'):
                continue
            t = P['tr'][s]
            for j, v in enumerate([co[s]['name'], co[s]['ccy'], P['date'], t['rc'], t['ra'], t['ro'], co[s]['acq_rate']], 1):
                w.put(r, j, v, rate=j >= 4, fill=F_KEY if j >= 4 else None)
            RATE[(i, s)] = r
            r += 1
    w.widths({'A': 20, 'B': 8, 'C': 12, 'D': 14, 'E': 14, 'F': 14, 'G': 14})
    RTt = names['RT']
    rate_x = lambda i, s, col: ref(RTt, RATE[(i, s)], {'rc': 4, 'ra': 5, 'ro': 6, 'acq': 7}[col]) if (i, s) in RATE else None
    for key, rows in IN.items():
        _src_copy(W(sh[key], expect), names[key].rsplit(' ', 1)[0], rows)
    # 입력 행 색인 (시트 행 = 입력 행 index + 3)
    SR = lambda key: [(j + 3, row) for j, row in enumerate(IN.get(key, [])[1:], 1) if any(v not in (None, '') for v in row)]
    CO_ROW = {_s(row[0]): rr for rr, row in SR('SCO')}
    CSTR = {_s(row[0]): rr for rr, row in SR('SCST')}
    cst_x = lambda path: ref(names['SCST'], CSTR[path], 2) if path in CSTR else None      # 전기 이월 상태 값
    CARR = [(rr, _s(row[0]), _s(row[1]), _s(row[2]), row[3]) for rr, row in SR('SCAR')]
    wsrc = W(sh['SRC'], expect)
    # 처분 종속기업 순자산(재구성) = 직전 기간 순자산 + 당기 순이익(처분일까지) - 배당
    for (c, a, i), rr in list(BAL.items()):
        if a != TECH or co[c].get('foreign'):
            continue
        v = Ps[i]['tr'][c]['fc'].get(a) if c in Ps[i]['tr'] else None
        if not v:
            continue
        pi = i - 1 if i > 0 and D_(Ps[i - 1]['date']) == D_(Ps[i]['fy_start']) - _dt.timedelta(days=1) else None
        lrw = next((row for _, row in SR('SEV') if _s(row[0]) == c and _s(row[2]) == '지배력상실'), None) if 'SEV' in names else None
        w_ = 1 if (lrw is not None and len(lrw) > 28 and _s(lrw[28]) not in ('', '손익입력')) else None
        x = None
        if pi is not None and w_ is None:
            parts = []
            for (c2, a2, k2), r2 in BAL.items():
                if c2 != c or a2 == TECH:
                    continue
                t2 = acc[a2]['type']
                cell = ref(SRCt, r2, 5 + k2)
                if k2 == pi and t2 in ('자산', '부채'):
                    parts.append(cell if SIGN[t2] > 0 else -cell)
                elif k2 == i and t2 in ('수익', '비용'):
                    parts.append(-cell if SIGN[t2] > 0 else cell)
            drs = [ref(names['SDV'], q_, 4) for q_, rw in SR('SDV') if _ival(rw[0]) == i + 1 and _s(rw[1]) == c and _s(rw[7]) in ('', '보통주')] if 'SDV' in names else []
            x = xsum(parts) - (xsum(drs) if drs else X('0', 0)) if parts else None
        fput(wsrc, rr, 5 + i, x, SIGN[acc[a]['type']] * v, '미완 working: 처분 종속기업 순자산 재구성', num=True, fill=F_CALC)
    cox = lambda s, col: ref(names['SCO'], CO_ROW[s], col) if s in CO_ROW else None     # 회사 시트 열(1부터)

    def filled(key, rr, col):
        row = IN[key][rr - 3]
        return len(row) >= col and row[col - 1] not in (None, '')

    def cell_x(key, rr, col):
        """원천 시트 칸 참조. 공란은 0."""
        return ref(names[key], rr, col) if filled(key, rr, col) else X('0', 0)
    common_div = lambda row: _s(row[7]) in ('', '보통주')       # 배당 구분 공란 = 보통주

    def co_tax(s):
        """회사 세율 칸. 공란이면 지배기업 세율 칸."""
        for c_ in (s, meta['parent']):
            if c_ in CO_ROW and filled('SCO', CO_ROW[c_], 5):
                return cox(c_, 5)
        return X('0', 0) if CO_ROW else None
    AQ_ROWS = {}
    for rr, row in SR('SAQ'):
        AQ_ROWS.setdefault(_s(row[0]), []).append((rr, _s(row[1])))

    def saq_x(s, a):
        """취득일 자본(기능통화) 부호 금액(대변 -). 행이 없으면 0."""
        rows_ = [rr for rr, aa in AQ_ROWS.get(s, []) if aa == a]
        if not rows_:
            return X('0', 0)
        x = xsum([ref(names['SAQ'], rr, 3) for rr in rows_])
        return x if SIGN[acc[a]['type']] > 0 else -x
    OWN = {}
    for rr, row in SR('SOWN'):
        if _s(row[1]) and _s(row[0]):
            OWN.setdefault(_s(row[1]), []).append((rr, _s(row[0])))
    EVR = {}
    for rr, row in SR('SEV'):
        if _s(row[0]) and hasattr(row[1], 'year'):
            EVR.setdefault(_s(row[0]), []).append((rr, row))

    def _dd(v):
        return v.date() if hasattr(v, 'date') else v

    def ev_last(s, i, strict=False):
        """기간 i 기준일(strict 면 기초 전일)까지 마지막 지분변동 행."""
        lim = D_(Ps[i]['fy_start']) - _dt.timedelta(days=1) if strict else D_(Ps[i]['date'])
        rows_ = sorted([(rr, row) for rr, row in EVR.get(s, []) if _dd(row[1]) <= lim and row[4] not in (None, '')
                        and _s(row[2]) not in ('지배력상실', '단계취득')], key=lambda x: _dd(x[1][1]))
        return rows_[-1] if rows_ else None

    def eff_x(s, i, depth=0):
        """지배기업 유효 지분율 수식: 소유관계 시트 경로 곱, 없으면 회사 시트 지분율(지분변동 시트 마지막 변동 후 지분율)."""
        if s == meta['parent'] or depth > 8:
            return X('1', 1)
        if s in OWN:
            parts = [ref(names['SOWN'], rr, 3) * eff_x(h, i, depth + 1) for rr, h in OWN[s]]
            return xsum(parts)
        ev = ev_last(s, i)
        if ev is not None:
            return ref(names['SEV'], ev[0], 5)
        return cox(s, 6)

    def nci_x(s, i):
        e = eff_x(s, i)
        return (X('1', 1) - e) if e is not None else None

    def neff_x(s, i):
        """기간 중 지분변동이 있으면 비지배율의 기간 가중 평균(이벤트일까지 손익 비율, 공란 = 일할). 없으면 None."""
        P = Ps[i]
        F0, d1 = D_(P['fy_start']), D_(P['date'])
        cur = sorted([(rr, row) for rr, row in EVR.get(s, []) if F0 <= _dd(row[1]) <= d1 and row[4] not in (None, '')
                      and _s(row[2]) not in ('지배력상실', '단계취득')], key=lambda x: _dd(x[1][1]))
        if not cur or s in OWN:
            return None
        acq_d = D_(co[s]['acq'])
        st = acq_d if acq_d >= F0 else F0
        N = (d1 - st).days + 1
        sv = names['SEV']
        parts, w_prev, p_prev = [], X('0', 0), ref(sv, cur[0][0], 4)
        for rr, row in cur:
            dw = ref(sv, rr, 2)
            wv = row[9] if row[9] not in (None, '') else max(0, (_dd(row[1]) - st).days) / N
            wx = X(f"IF({ref(sv, rr, 10).f}=\"\",MAX(0,{dw.f}-{_date_f(st)})/{N},{ref(sv, rr, 10).f})", wv)
            parts.append((X('1', 1) - p_prev) * (wx - w_prev))
            w_prev, p_prev = wx, ref(sv, rr, 5)
        parts.append((X('1', 1) - p_prev) * (X('1', 1) - w_prev))
        return xsum(parts)
    FXH = {}
    for rr, row in SR('SFXH'):
        FXH.setdefault(_s(row[0]), []).append((rr, row))
    half = 15
    half_x = X('15', 15)
    for rr, row in SR('SST'):
        if '월할' in _s(row[0]):
            half = int(_fnum(row[1]) or 15)
            half_x = ref(names['SST'], rr, 2)

    # ================================================================ 조정분개 배치(행 계획)와 값 등록
    AJt = names['AJ']
    plan = []
    JL = []                     # 조정분개 줄: dict(r, i, e, J)
    pblk = {}
    hdr_row = None
    r = 3
    for i, P in enumerate(Ps):
        plan.append(('plabel', r, P['label']))
        r += 1
        plan.append(('hdr', r))
        hdr_row = hdr_row or r
        r += 1
        a0 = r
        blks = [s for s in meta['order'] if any(e['blk'] == s for e in P['entries'])]
        blks += [b for b in dict.fromkeys(e['blk'] for e in P['entries']) if b not in blks]
        for bi, b in enumerate(blks):
            asc = meta.get('assoc') or {}
            nm = co[b]['name'] if b in co else (f"{asc[b]['name']} ({asc[b]['kind'] or '관계기업'} 지분법)" if b in asc else '연결실체 공통')
            plan.append(('blk', r, f'{roman(bi)}. {nm}'))
            r += 1
            es = [e for e in P['entries'] if e['blk'] == b]
            secs = sorted(dict.fromkeys(e['sec'] for e in es), key=lambda s: SEC_ORDER.get(s, 9))
            for si, sec in enumerate(secs, 1):
                tags = list(dict.fromkeys(e['tag'] for e in es if e['sec'] == sec))
                plan.append(('sec', r, f'{roman(bi)}-{si}. {SEC_NAME.get(sec, sec)} : {", ".join(tags)}'))
                r += 1
                start = r
                jes = []
                for e in [x for x in es if x['sec'] == sec]:
                    if jes and (jes[-1][0]['memo'], jes[-1][0]['tag'], jes[-1][0]['kind']) == (e['memo'], e['tag'], e['kind']):
                        jes[-1].append(e)
                    else:
                        jes.append([e])
                for ji, je in enumerate(jes, 1):
                    je = [e for e in je if e['amt'] > 0] + [e for e in je if not e['amt'] > 0]
                    J = dict(i=i, jno=f'{roman(bi)}-{si}-{ji:02d}', lines=[], kind=je[0]['kind'], sec=sec, memo=je[0]['memo'], blk=b)
                    for li, e in enumerate(je):
                        Ln = dict(r=r, i=i, e=e, J=J, li=li)
                        J['lines'].append(Ln)
                        JL.append(Ln)
                        plan.append(('line', Ln))
                        r += 1
                plan.append(('chk', r, start))
                r += 1
            r += 1
        r += 1
        pblk[i] = (a0, max(r - 1, a0 + 1))
    aj_last = max(r, 7)
    for Ln in JL:
        e = Ln['e']
        _BK.val[(AJt, f'{"E" if e["amt"] > 0 else "F"}{Ln["r"]}')] = abs(e['amt'])
        if is_pl(e['acct']):
            _BK.val[(AJt, f'J{Ln["r"]}')] = -e['amt']
    carry_acct = lambda a: RE_ if is_pl(a) else a
    ADJ_KINDS = ('미실현재고', '미실현유형자산')
    ICT = ('내부충당금', '내부사채', '내부리스', '내부보증')

    def adj_flag(Ln):
        """비지배 배분 순이익 조정 귀속 회사(PPA 상각은 그 종속기업, 내부 미실현은 판매회사, 내부 충당금·사채·리스는 손익을 인식한 회사가 종속기업일 때,
        수기조정은 비지배 배분 Y 인 블록 종속기업)."""
        e = Ln['e']
        if e['sec'] == '당기' and is_pl(e['acct']):
            if e['kind'] == 'PPA상각':
                return e['blk']
            if e['kind'] in ADJ_KINDS:
                m_ = re.search(r'(?:^|\s)(\S+)에서 (\S+)로', Ln['J']['memo'] or '') or re.search(r' 판매 (\S+) 매입 (\S+) ', Ln['J']['memo'] or '')
                if m_ and m_.group(1) in co and m_.group(1) != meta['parent']:
                    return m_.group(1)
            if e['kind'] == '수기조정' and (co.get(e['blk']) or {}).get('nci', 0) > 0:
                for _, row in SR('SMAN'):        # 비지배 배분 칸 Y 인 입력 행
                    if _ival(row[0]) == Ln['i'] + 1 and _s(row[1]) == e['blk'] and _s(row[3]) == _s(Ln['J']['memo']) and _s(row[4]) == e['acct'] \
                            and len(row) > 9 and _s(row[9]).upper() == 'Y' and abs(_fnum(row[6]) - _fnum(row[7]) - e['amt']) <= 0.5:
                        return e['blk']
            if e['kind'] in ICT:
                pat = {'내부충당금': r'^(\S+) 내부 채권\(', '내부사채': r' 보유 (\S+) 발행 사채',
                       '내부보증': (r' 보증 (\S+) 금융보증 제거' if e['sub'] == '피보증회사 보증비용 제거' else r'^\S+ (\S+) 보증 ')}.get(e['kind']) \
                    or (r'(\S+) 제공 ' if e['sub'] == '리스제공자 리스수익 제거' else r' 제공 (\S+) 이용')
                m_ = re.search(pat, Ln['J']['memo'] or '')
                if m_ and m_.group(1) in co and m_.group(1) != meta['parent'] and co[m_.group(1)].get('nci', 0) > 0:
                    return m_.group(1)
        return ''
    DT_CATS = {'PPA': ('투자자본상계', 'PPA상각', '환산'), '미실현재고': ('미실현재고',), '미실현유형자산': ('미실현유형자산',),
               '외부차이': ('외부차이이연법인세',)}

    def dt_key(e):
        """이연법인세 롤포워드 구분(범주|기초·취득·당기손익·기타포괄손익·환산·처분). consol_tax.rollforward 와 같은 분류."""
        if e['acct'] not in (A['DTA'], A['DTL']):
            return ''
        cat = next((c for c, ks in DT_CATS.items() if e['kind'] in ks), None)
        if cat is None and e['kind'] == '처분' and e.get('dtcat') in ('PPA', '외부차이'):
            cat = e['dtcat']
        if cat is None:
            return ''
        b = {'개시': 'open', '취득시점': 'acq', '처분': 'disp'}.get(e['sec'])
        if e['sec'] == '당기':
            b = {'PL': 'pl', 'OCI': 'oci', 'FX': 'fx'}.get(e.get('dtside'))
        return f'{cat}|{b}' if b else ''
    for Ln in JL:
        Ln['key'] = f"{Ln['e']['blk']}|{Ln['e']['kind']}|{carry_acct(Ln['e']['acct'])}"
        Ln['adj'] = adj_flag(Ln)
        Ln['up'] = ''
        if Ln['e']['kind'] == '미실현재고' and Ln['e']['sec'] == '당기' and '기말 재고 미실현이익' in (Ln['J']['memo'] or ''):
            m_ = re.search(r'(?:^|\s)(\S+)에서 (\S+)로', Ln['J']['memo'] or '')
            if m_ and m_.group(1) in co and m_.group(1) != meta['parent']:
                Ln['up'] = m_.group(1)
        Ln['dt'] = dt_key(Ln['e'])
    LINES = {i: [Ln for Ln in JL if Ln['i'] == i] for i in range(nP)}
    AJ = q('AJ')
    rng = lambda c, i: f'{AJ}!${c}${pblk[i][0]}:${c}${pblk[i][1]}'

    AJ_GET = {'D': lambda L: L['e']['acct'], 'O': lambda L: L['e']['blk'], 'M': lambda L: L['e']['kind'],
              'P': lambda L: L['key'], 'Q': lambda L: L['e'].get('nci') or '', 'R': lambda L: L['adj'],
              'S': lambda L: L['e']['sec'], 'A': lambda L: 'PL' if is_pl(L['e']['acct']) else 'BS',
              'L': lambda L: L['e'].get('cf') or '', 'T': lambda L: L['dt'], 'U': lambda L: L['up'],
              'V': lambda L: L['e'].get('oci') or ''}

    def aj_match(L, crit):
        return all((AJ_GET[c_](L) != v_[2:]) if v_.startswith('<>') else (AJ_GET[c_](L) == v_) for c_, v_ in crit.items())

    def aj_sumifs(i, crit, signed=True):
        """기간 i 조정분개 중 crit(열 -> 값) 줄의 차변 - 대변 합계식(signed) 과 값."""
        cs = ','.join(f'{rng(col, i)},"{v}"' for col, v in crit.items())
        v = sum(L['e']['amt'] for L in LINES[i] if aj_match(L, crit))
        f = f'SUMIFS({rng("E", i)},{cs})-SUMIFS({rng("F", i)},{cs})'
        return X(f, v)

    def aj_lines(ls):
        """조정분개 줄 목록의 차변 - 대변 합계를 줄 셀로 직접 더한다(이어진 행은 SUM 으로 묶음).
        분개가 다시 참조하는 근거 칸에는 범위 합계(aj_sumifs) 대신 이 식을 쓴다. 범위 합계는 그 분개 줄까지 품어 순환 참조가 된다."""
        ls = sorted(ls, key=lambda L: L['r'])
        f, n = '', 0
        while n < len(ls):
            m2 = n
            while m2 + 1 < len(ls) and ls[m2 + 1]['r'] == ls[m2]['r'] + 1:
                m2 += 1
            a_, b_ = ls[n]['r'], ls[m2]['r']
            if a_ == b_:
                f += f"+{AJ}!E{a_}" if ls[n]['e']['amt'] > 0 else f"-{AJ}!F{a_}"
            else:
                f += f"+SUM({AJ}!E{a_}:E{b_})-SUM({AJ}!F{a_}:F{b_})"
            n = m2 + 1
        return X(f.lstrip('+') or '0', sum(L['e']['amt'] for L in ls))

    def aj_cells(i, crit):
        """aj_sumifs 와 같은 조건의 줄 셀 합계. 식이 너무 길면 범위 합계."""
        x = aj_lines([L for L in LINES[i] if aj_match(L, crit)])
        return x if len(x.f) < 4000 else aj_sumifs(i, crit)

    # ================================================================ 5. 환산_working
    w = W(sh['FX'], expect)
    FXt = names['FX']
    title_row(w, '해외종속기업 환산')
    r = 3
    refs['cta'] = {}
    TRC = {}              # (기간, 회사, 계정) -> [표시통화 행]
    FXB = {}              # (기간, 회사) -> dict(rows={계정: 행}, a, b, cta)
    from consol_events import CAPITAL, CASH_SIGN, ICOST_COL, K_SIGN, TYPES

    def rfx_of(i, s):
        """엔진 M21 재구성 근거(해외 첫 기간 전 지분변동 구간, 이벤트일 환율 자본, 기초 금액 되돌림). 없으면 빈 dict."""
        P_ = Ps[i]
        x_ = (P_.get('recon_fx') or {}).get(s) or {}
        if not x_ and s in (P_.get('open_less') or {}):
            x_ = dict(open_less=P_['open_less'][s])
        return x_

    def ev_type(row):
        return TYPES.get(_s(row[2]).replace(' ', '').replace('(지배력유지)', ''))

    def ev_rows(s, lo=None, hi=None, types=None):
        """지분변동 시트 행(일자, 행 순). lo <= 이벤트일 <= hi, 유형 제한."""
        return sorted([(rr, row) for rr, row in EVR.get(s, []) if (lo is None or _dd(row[1]) >= lo) and (hi is None or _dd(row[1]) <= hi)
                       and (ev_type(row) in types if types else True)], key=lambda x: (_dd(x[1][1]), x[0]))

    def ev_k(rr, row):
        """종속기업 순자산 변동액(기능통화, 증자 +, 감자·자기주식 취득 -)."""
        v = cell_x('SEV', rr, 8)
        sg = K_SIGN.get(ev_type(row), 0)
        return X(f'ABS({v.f})' if sg > 0 else f'-ABS({v.f})', sg * abs(v.v)) if sg else X('0', 0)

    def cap_rate_x(i, s):
        """당기 자본 변동 이벤트의 순자산 변동액 가중 환율(이벤트일 환율 칸, 공란 = 평균환율)."""
        evs = ev_rows(s, D_(Ps[i]['fy_start']), D_(Ps[i]['date']), CAPITAL)
        rx = [ref(names['SEV'], rr, 9) if filled('SEV', rr, 9) else rate_x(i, s, 'ra') for rr, _ in evs]
        if not evs or any(x_ is None for x_ in rx):
            return None
        if len(evs) == 1:
            return rx[0]
        ks = [ev_k(rr, row) for rr, row in evs]
        return xsum([k_ * r_ for k_, r_ in zip(ks, rx)]) / xsum(ks)
    for i, P in enumerate(Ps):
        pi = prev_fy(i)
        for s in P['scope'][1:]:
            if not co[s]['foreign']:
                continue
            T = P['tr'][s]
            w.put(r, 1, f'{P["label"]} {co[s]["name"]} ({co[s]["ccy"]})', bold=True)
            r += 1
            for j, h in enumerate(['계정과목', '계정유형', '기능통화(부호)', '환율 구분', '적용 환율', '표시통화(부호)',
                                   '기초 기능통화', '기초 표시통화', '배당(표시통화)'], 1):
                w.put(r, j, h, hdr=True)
            r += 1
            s0 = r
            blk = dict(rows={}, a=s0)
            pb = FXB.get((pi, s)) if pi is not None else None
            acq_in = D_(co[s]['acq']) and D_(co[s]['acq']) >= D_(P['fy_start'])
            div_rows = [(rr, row) for rr, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[1]) == s and common_div(row)]
            div_x = xsum([ref(names['SDV'], rr, 4) for rr, _ in div_rows]) if div_rows else None
            for a, t, v, kind, rate, x in T['rows']:
                w.put(r, 1, a)
                w.put(r, 2, t)
                if kind == '환산차이':
                    w.put(r, 4, kind)
                    fput(w, r, 6, X(f'-SUM(F{s0}:F{r - 1})', -sum(_BK.val.get((FXt, f'F{rr}'), float('nan')) for rr in range(s0, r))) if r > s0 else None, x,
                         '미완 working: 해외 환산', num=True, fill=F_CALC)
                    FXB_cta = r
                    TRC.setdefault((i, s, a), []).append(r)
                    r += 1
                    continue
                cx = bal_x(s, a, i)
                fput(w, r, 3, cx, v, '미완 working: 처분 종속기업 순자산 재구성', tol=0.001, num=True, fill=F_CALC)
                w.put(r, 4, kind)
                C_ = ref(FXt, r, 3, FXt)
                if kind in ('기말', '평균'):
                    rx = rate_x(i, s, 'rc' if kind == '기말' else 'ra')
                    if rx is not None:
                        w.put(r, 5, '=' + rx.f, rate=True, val=rx.v)
                    fput(w, r, 6, (C_ * rx).rnd() if rx is not None else None, x, '미완 working: 해외 환산', num=True, fill=F_CALC)
                else:
                    # 자본(역사적): 기초 표시통화 + 배당(배당일 환율 원화) + (기능통화 변동 - 배당 기능통화) x 평균환율
                    ra_ = rate_x(i, s, 'ra')
                    G_ = H_ = None
                    if pb is not None and not acq_in:
                        if a in pb['rows']:
                            G_ = ref(FXt, pb['rows'][a], 3, FXt)
                            H_ = ref(FXt, pb['rows'][a], 6, FXt)
                        else:
                            G_, H_ = X('0', 0), X('0', 0)
                        if a == RE_:
                            plr = [rr for aa, rr in pb['rows'].items() if is_pl(aa)]
                            G_ = G_ + xsum([ref(FXt, rr, 3, FXt) for rr in plr])
                            H_ = H_ + xsum([ref(FXt, rr, 6, FXt) for rr in plr])
                    elif acq_in and rate_x(i, s, 'acq') is not None:
                        # 당기 취득: 기초 = 취득일 자본(기능통화) x 취득일 환율
                        G_ = saq_x(s, a)
                        H_ = (G_ * rate_x(i, s, 'acq')).rnd()
                    elif pi is None and not acq_in and any(k_.startswith(f'subs|{s}|eq_hist|') for k_ in CSTR):
                        # 첫 기간 전기 이월: 기초 기능통화·표시통화(역사적) = 전기 이월 상태
                        G_ = cst_x(f'subs|{s}|eq_fc|{a}') or X('0', 0)
                        H_ = cst_x(f'subs|{s}|eq_hist|{a}') or X('0', 0)
                    elif pi is None and not acq_in and rate_x(i, s, 'ro') is not None and ra_ is not None:
                        # 첫 기간 재구성 기초: 기능통화 = 기준일 잔액(이익잉여금은 배당 가산 전), 표시통화 = 취득일 자본 x 취득일 환율
                        # + 자본환율 이력 행 + 남는 변동 x 개시환율(환율 시트 개시환율 칸, 이력이 없으면 평균환율 가정)
                        G_ = C_ - (div_x / ra_ if (a == RE_ and div_x is not None and div_x.v) else X('0', 0))
                        if a in rfx_of(i, s).get('open_less', {}):
                            # 첫 기간 중 자본 변동 이벤트, 기초 금액 미입력: 기준일 잔액에서 당기 순자산 변동액을 되돌린다
                            G_ = G_ + xsum([ev_k(rr_, row_) for rr_, row_ in ev_rows(s, D_(P['fy_start']), D_(P['date']), CAPITAL)])
                        hrows = [(rr, row) for rr, row in FXH.get(s, []) if _s(row[1]).replace(' ', '').startswith(('자본', '증감'))
                                 and _s(row[2]) == a]
                        sg = SIGN[t]
                        used = xsum([ref(names['SFXH'], rr, 5) * sg for rr, _ in hrows]) if hrows else X('0', 0)
                        h_rows = xsum([(ref(names['SFXH'], rr, 5) * sg * ref(names['SFXH'], rr, 6)).rnd() for rr, _ in hrows]) if hrows else X('0', 0)
                        A0 = saq_x(s, a)
                        if a in rfx_of(i, s).get('event_rate', {}):
                            # 첫 기간 전 자본 변동 이벤트(이력 행 없음): 이벤트일 환율로 잰 원화
                            eq_ = ev_rows(s, None, D_(P['fy_start']) - _dt.timedelta(days=1), CAPITAL)
                            H_ = (A0 * rate_x(i, s, 'acq')).rnd() + h_rows - xsum([(ev_k(rr_, row_) * ref(names['SEV'], rr_, 9)).rnd() for rr_, row_ in eq_])
                        else:
                            H_ = (A0 * rate_x(i, s, 'acq')).rnd() + h_rows + ((G_ - A0 - used) * rate_x(i, s, 'ro')).rnd()
                    xx = None
                    if G_ is not None and ra_ is not None and G_.v == G_.v and H_.v == H_.v:
                        fput(w, r, 7, G_, G_.v, '미완 working: 해외 환산', num=True, fill=F_CALC)
                        fput(w, r, 8, H_, H_.v, '미완 working: 해외 환산', num=True, fill=F_CALC)
                        Gx, Hx = ref(FXt, r, 7, FXt), ref(FXt, r, 8, FXt)
                        if a == RE_ and div_x is not None and div_x.v:
                            w.put(r, 9, '=' + div_x.f, num=True, fill=F_CALC, val=div_x.v)
                            Ix = ref(FXt, r, 9, FXt)
                            body = Hx + Ix + ((C_ - Gx - Ix / ra_) * ra_).rnd()
                        else:
                            rw_ = cap_rate_x(i, s) if '이벤트일' in kind else None
                            body = Hx + ((C_ - Gx) * (rw_ if rw_ is not None else ra_)).rnd()
                        xx = X(f'IF({C_.f}=0,0,{body.f})', 0 if not v else body.v)
                    cat = '첫 기간 개시: 해외 자본 역사적 환산' if pi is None and not acq_in else '미완 working: 해외 자본 역사적 환산'
                    fput(w, r, 6, xx, x, cat, num=True, fill=F_CALC)
                    if v:
                        w.put(r, 5, f'=IF(C{r}=0,0,F{r}/C{r})', rate=True, val=x / v)
                blk['rows'][a] = r
                TRC.setdefault((i, s, a), []).append(r)
                r += 1
            blk['b'] = r - 1
            FXB[(i, s)] = blk
            w.put(r, 1, '대차차이')
            w.put(r, 3, '=' + _sum('C', s0, r - 1), num=True, fill=F_CHK, exp=0)
            w.put(r, 6, '=' + _sum('F', s0, r - 1), num=True, fill=F_CHK, exp=0)
            _rule(w.ws, r, 1, 6)
            r += 2
    fx_end = r
    w.widths({'A': 30, 'B': 18, 'C': 20, 'D': 12, 'E': 14, 'F': 20, 'G': 18, 'H': 18, 'I': 16})

    # ================================================================ 연결정산표 배치(행·열·기대값)
    L = _wk_layout(meta, form, Ps, fixed)
    cms, VAL = [], []
    for i, P in enumerate(Ps):
        adj = {}
        for e in P['entries']:
            k_ = (e['acct'], adj_type(e['kind']))
            d_, c_ = adj.get(k_, (0, 0))
            adj[k_] = (d_ + e['amt'], c_) if e['amt'] > 0 else (d_, c_ - e['amt'])
        cms.append(_wk_cols(P, i > 0))
        VAL.append(_wk_values(L, P, adj))
    wk_disc = {}
    for part in ('BS', 'PL'):
        for n in L[part]:
            if n is not None and n.get('disc'):
                wk_disc.setdefault((part, n['disc']), n)
    acct_row = {n['acct']: n for n in L['BS'] + L['PL'] if n is not None and n['kind'] == 'leaf'}
    WKt = lambda part, i: names[('WB' if part == 'BS' else 'WP', i)]
    wk_x = lambda part, i, n, col='연결': ref(WKt(part, i), n['r'], cms[i][col])

    def co_cell(i, c, n):
        """정산표 회사 열 잎 셀 수식: 국내 = 회사별 잔액, 해외 = 환산 working 표시통화."""
        a, s_ = n['acct'], n['s']
        P = Ps[i]
        v = s_ * P['tr'][c]['krw'].get(a, 0)
        if co[c].get('foreign') and c != meta['parent']:
            rows_ = TRC.get((i, c, a), [])
            x = xsum([ref(FXt, rr, 6) for rr in rows_]) if rows_ else None
        else:
            x = bal_x(c, a, i)
        if x is not None and s_ < 0:
            x = -x
        if x is None and not v:
            x = X('0', 0)
        return x, v
    pl_ni_cell = {}
    for i, P in enumerate(Ps):
        for part, key, ttl in (('BS', ('WB', i), '연결정산표 재무상태표'), ('PL', ('WP', i), '연결정산표 손익계산서')):
            w = W(sh[key], expect)
            _wk_sheet(w, ttl, part, L, P, i, Ps, cms, VAL, names, co, rng, None, co_cell)
            ptitle[w.ws.title] = (4, 5)
    for i, P in enumerate(Ps):
        for c in P['scope']:
            pl_ni_cell[(i, c)] = ref(WKt('PL', i), L['ni']['r'], cms[i][c])

    # ================================================================ PPA영업권 (취득 순자산, 상각 스케줄)
    w = W(sh['PPA'], expect)
    PPAt = names['PPA']
    title_row(w, '취득 시 영업권 산정과 PPA 상각')
    r = 3
    done = set()
    ACQ = {}            # 회사 -> dict(nav_fc 셀 행, cons 행, nci 행)
    PP_ROWS = {(_s(row[0]), _s(row[1])): rr for rr, row in SR('SPPA')}
    ppa_src = lambda s, item, col: ref(names['SPPA'], PP_ROWS[(s, item)], col) if (s, item) in PP_ROWS else None

    def ppa_tax(s, item):
        """PPA 시트 세율 칸(0 은 세효과 없음). 공란이면 회사 세율."""
        rr = PP_ROWS.get((s, item))
        return ref(names['SPPA'], rr, 9) if rr is not None and filled('SPPA', rr, 9) else co_tax(s)
    has_car = lambda s: any(k_.startswith(f'subs|{s}|') for k_ in CSTR)

    def tax_row(s, no, col, lo=0):
        """기간별세율 시트에서 기준일 번호 lo~no 중 마지막으로 채운 칸. 없으면 None."""
        rows_ = sorted((_ival(row[1]), rr) for rr, row in SR('STAX') if _s(row[0]) == s and filled('STAX', rr, col) and lo <= (_ival(row[1]) or 0) <= no)
        return ref(names['STAX'], rows_[-1][1], col) if rows_ else None

    def ppa_rate(i, s, item, after=False, opening=False):
        """PPA 이연법인세 세율. 기간 중 상각에는 전기까지의 세율, after 는 그 기간 재측정 뒤 세율, opening 은 첫 기간 전 재측정 뒤 세율."""
        acq_in = D_(co[s]['acq']) >= D_(Ps[i]['fy_start'])
        no = 0 if opening else i + 1 if after else i
        x = None if (acq_in and not after) else tax_row(s, no, 3, 1 if (has_car(s) and not after) else 0)
        if x is None and has_car(s):
            j = next((n for n, y in enumerate(meta['ppa'].get(s, [])) if y['item'] == item), None)
            x = cst_x(f'subs|{s}|led|ptx|{j}')
        return x if x is not None else ppa_tax(s, item)

    def ppa_rest_tax(i, s, upto, rate):
        """upto 전날까지 상각·실현을 뺀 남은 공정가치 차액 x rate(항목) 합계(기능통화)."""
        out = []
        for k, y in enumerate(meta['ppa'].get(s, [])):
            fv, tx = ppa_src(s, y['item'], 4), rate(y['item'])
            if fv is None or tx is None or cox(s, 8) is None:
                return None
            left = X('1', 1)
            if y['amort'] and y['life']:
                life, e_ = ppa_src(s, y['item'], 6), upto - _dt.timedelta(days=1)
                left = left - X(f'MIN({life.f},{_am_x(cox(s, 8).f, _date_f(e_), half_x.f)})', min(y['life'], _am_v(D_(co[s]['acq']), e_, half))) / life
            q_ = rl_x(i, s, k, y['item'], upto)
            out.append(fv * (left - q_ if q_ is not None else left) * tx)
        return xsum(out)

    def ppa_retax_x(i, s, opening=False):
        """PPA 이연법인세 세율 변동 재측정(이연법인세부채 감소 +)."""
        upto = D_(Ps[i]['fy_start']) if opening else D_(Ps[i]['date']) + _dt.timedelta(days=1)
        a = ppa_rest_tax(i, s, upto, (lambda it: ppa_tax(s, it)) if opening else (lambda it: ppa_rate(i, s, it)))
        b = ppa_rest_tax(i, s, upto, lambda it: ppa_rate(i, s, it, after=not opening, opening=opening))
        if a is None or b is None:
            return None
        if co[s].get('foreign'):
            rx = rate_x(i, s, 'ro' if opening else 'ra')
            return None if rx is None else -((b - a) * rx).rnd()
        return a.rnd() - b.rnd()
    for i, P in enumerate(Ps):
        for s in P['scope'][1:]:
            info = P['info'][s].get('acq')
            c = co[s]
            recon = (not info and s not in done and prev_fy(i) is None and c.get('acq') and D_(c['acq']) < D_(P['fy_start'])
                     and any(e['blk'] == s and e['sec'] == '개시' and e['kind'] == '투자자본상계' for e in P['entries'])
                     and s in AQ_ROWS and cox(s, 9) is not None and cox(s, 6) is not None
                     and all((s, it['item']) in PP_ROWS for it in meta['ppa'].get(s, [])))
            if (not info and not recon) or s in done:
                continue
            done.add(s)
            w.put(r, 1, f'{c["name"]} 취득일 {c["acq"]} 지분율 {c["share"]:.2%}', bold=True)
            r += 1
            for j, h in enumerate(['항목', '기능통화', '표시통화', '취득일 환율'], 1):
                w.put(r, j, h, hdr=True)
            r += 1
            rx = (cox(s, 10) if c['foreign'] else None)
            if c['foreign'] and rx is not None:
                w.put(r, 4, '=' + rx.f, rate=True, val=c['acq_rate'])
            elif c['foreign']:
                w.put(r, 4, c['acq_rate'], rate=True, cat='미완 working: 취득일 환율')
            else:
                w.put(r, 4, '=1', rate=True, val=1)
            rcell = ref(PPAt, r, 4, PPAt)
            s0 = r
            eq_x = xsum([ref(names['SAQ'], rr, 3) for rr, a in AQ_ROWS.get(s, [])]) if s in AQ_ROWS else None
            fv_x = xsum([ppa_src(s, it['item'], 4) for it in meta['ppa'].get(s, [])]) if all(
                (s, it['item']) in PP_ROWS for it in meta['ppa'].get(s, [])) else None
            tx_x = None
            if fv_x is not None:
                parts = []
                for it in meta['ppa'].get(s, []):
                    tr_ = ppa_tax(s, it['item'])
                    parts.append(ppa_src(s, it['item'], 4) * tr_ if tr_ is not None else None)
                tx_x = None if any(p is None for p in parts) else -xsum(parts)
            if recon and tx_x is None:
                tx_x = X('0', float('nan'))
            if recon:
                # 첫 기간 전 취득(이월 자료 없음, 개시 재구성): 취득일 자료로 같은 산정을 다시 한다
                fvn = eq_x.v + fv_x.v + tx_x.v
                nci_v = r0((1 - cox(s, 6).v) * fvn * c['acq_rate'])
                info = dict(na_fc=eq_x.v, fvd_fc=fv_x.v, dtl_fc=-tx_x.v, fv_net_fc=fvn, rate=c['acq_rate'], nci=nci_v)
                info['gw'] = cox(s, 9).v + nci_v - sum(r0(v_ * c['acq_rate']) for v_ in (eq_x.v, fv_x.v, tx_x.v))
            items = [('취득일 순자산 장부금액', info['na_fc'], eq_x), ('공정가치 차액', info['fvd_fc'], fv_x),
                     ('공정가치 차액 이연법인세부채', -info['dtl_fc'], tx_x)]
            for lab, v, x in items:
                w.put(r, 1, lab)
                fput(w, r, 2, x, v, '미완 working: 취득 순자산', tol=0.01, blank0=False, num=True, fill=F_CALC)
                w.put(r, 3, f'=ROUND(B{r}*D{s0},0)', num=True, val=r0(v * info['rate']))
                r += 1
            w.put(r, 1, '식별가능 순자산 공정가치', bold=True)
            w.put(r, 2, f'=SUM(B{s0}:B{r - 1})', num=True, bold=True, val=info['fv_net_fc'])
            w.put(r, 3, f'=SUM(C{s0}:C{r - 1})', num=True, bold=True, val=sum(r0(v * info['rate']) for _, v, _ in items))
            _rule(w.ws, r, 1, 3)
            nav = r
            r += 1
            stp = P['info'][s].get('step')
            if stp:
                srr = next((rr for rr, row in EVR.get(s, []) if _s(row[2]) == '단계취득'), None)
                w.put(r, 1, '이전대가(추가 취득 대가)')
                fput(w, r, 3, ref(names['SEV'], srr, 6) if srr else None, stp['C'], '미완 working: 단계취득 대가', num=True, fill=F_CALC)
                r += 1
                w.put(r, 1, f'이전 보유지분 {stp["p0"]:.2%} 취득일 공정가치({stp["cls"]})')
                fput(w, r, 3, ref(names['SEV'], srr, 15) if srr else None, stp['fv'], '미완 working: 단계취득 대가', num=True, fill=F_CALC)
                r += 1
                w.put(r, 1, '연결상 취득대가 합계')
                w.put(r, 3, f'=C{r - 2}+C{r - 1}', num=True, val=stp['C'] + stp['fv'])
            else:
                w.put(r, 1, '이전대가')
                fput(w, r, 3, cox(s, 9), cox(s, 9).v if recon else c['cons'], '미완 working: 이전대가', blank0=False, num=True, fill=F_CALC)
            cr_ = r
            r += 1
            w.put(r, 1, '비지배지분 (순자산 공정가치 x 비지배율)')
            nx = None
            share = cox(s, 6)
            if share is not None:
                nx = ((X('1', 1) - share) * ref(PPAt, nav, 2, PPAt) * rcell).rnd()
            fput(w, r, 3, nx, info['nci'], '미완 working: 취득 비지배지분', blank0=False, num=True, fill=F_CALC)
            nr = r
            r += 1
            w.put(r, 1, '영업권(염가매수차익)', bold=True)
            w.put(r, 3, f'=C{cr_}+C{nr}-C{nav}', num=True, bold=True, exp=info['gw'])
            _rule(w.ws, r, 1, 3, dbl=True)
            ACQ[s] = dict(nav=nav, cons=cr_, nci=nr, rate=s0, eq_rows=AQ_ROWS.get(s, []))
            r += 2
    # PPA 상각 스케줄: 기간 x 항목 한 줄. 개월 = 시작(회계연도 시작, 취득일 중 늦은 날)부터 기준일(처분일)까지, 내용연수 잔여 한도
    w.put(r, 1, 'PPA 상각 스케줄', bold=True)
    r += 1
    hd = ['종속기업', '항목', '기준일', '공정가치 차액(기능통화)', '내용연수(월)', '상각 시작일', '상각 종료일', '기초 누적 개월',
          '당기 개월', '상각액(기능통화)', '적용 환율', '상각액(표시통화)', '세율', '세효과(표시통화)',
          '세효과 대상 잔액(상각 전)', '세효과 대상 잔액(상각 후)']
    for j, h in enumerate(hd, 1):
        w.put(r, j, h, hdr=True)
    r += 1
    SCHED = {}          # (기간, 회사, 항목) -> 행
    PREAL = {}
    for rr, row in SR('SPPR'):
        if hasattr(row[2], 'year'):
            PREAL.setdefault((_s(row[0]), _s(row[1])), []).append((_dd(row[2]), rr))
    for v_ in PREAL.values():
        v_.sort()
    real_q = lambda rr: ref(names['SPPR'], rr, 4) if filled('SPPR', rr, 4) else X('1', 1)     # 실현 비율 공란 = 전액

    def rl_x(i, s, k, item, upto):
        """upto 전까지 실현 비율 누계: 전기 이월 상태 + 입력 행."""
        base = cst_x(f'subs|{s}|led|rl|{k}')
        lo = D_(Ps[0]['fy_start']) if any(k_.startswith(f'subs|{s}|') for k_ in CSTR) else None
        qs = [real_q(rr) for d_, rr in PREAL.get((s, item), []) if d_ < upto and (lo is None or d_ >= lo)]
        return xsum(([base] if base is not None else []) + qs) if (base is not None or qs) else None

    def dtl_rest_x(i, s):
        """기초 세효과 대상 잔액 = 항목별 남은 공정가치 차액(기초 누적 상각·실현 차감) x 세율 합계."""
        F0 = D_(Ps[i]['fy_start'])
        out = []
        for k, y in enumerate(meta['ppa'].get(s, [])):
            fv, tx = ppa_src(s, y['item'], 4), ppa_rate(i, s, y['item'])
            if fv is None or tx is None:
                return None
            if y['amort'] and y['life'] and cox(s, 8) is not None and D_(co[s]['acq']) < F0:
                life = ppa_src(s, y['item'], 6)
                F1 = F0 - _dt.timedelta(days=1)
                cm = X(f'MIN({life.f},{_am_x(cox(s, 8).f, _date_f(F1), half_x.f)})', min(y['life'], _am_v(D_(co[s]['acq']), F1, half)))
                fv = fv * (X('1', 1) - cm / life)
            q_ = rl_x(i, s, k, y['item'], F0)
            out.append((fv * (X('1', 1) - q_) if q_ is not None else fv) * tx)
        return xsum(out)
    DTLB = {}           # (기간, 회사) -> 세효과 대상 잔액(직전 항목까지 반영) 셀

    def dtl_step(r_, i, s, c_pre, c_post, dec):
        """국내 종속기업 세효과 = ROUND(반영 전 잔액) - ROUND(반영 후 잔액). 첫 항목의 반영 전 잔액은 이월 자료가 있으면 전기말 장부."""
        pre, rest = DTLB.get((i, s)), None
        if pre is None:
            rest = dtl_rest_x(i, s)
            if rest is None:
                return None
            bk = cst_x(f'subs|{s}|led|dtl_book') if prev_fy(i) is None else None
            pre = -bk if bk is not None else rest
        w.put(r_, c_pre, '=' + pre.f, num=True, fill=F_CALC, val=pre.v)
        a0 = ref(PPAt, r_, c_pre, PPAt)
        post = (rest if rest is not None else a0) - dec
        w.put(r_, c_post, '=' + post.f, num=True, fill=F_CALC, val=post.v)
        a1 = ref(PPAt, r_, c_post, PPAt)
        DTLB[(i, s)] = a1
        return a0.rnd() - a1.rnd()
    for i, P in enumerate(Ps):
        F0 = D_(P['fy_start'])
        for s in meta['subs']:
            if s not in P['scope']:
                continue
            c = co[s]
            for it in meta['ppa'].get(s, []):
                if not it['amort'] or not it['life']:
                    continue
                es_ = [e for e in P['entries'] if e['blk'] == s and e['kind'] == 'PPA상각' and e['sec'] == '당기'
                       and f'PPA {it["item"]} ' in e['memo']]
                x_eng = sum(e['amt'] for e in es_ if e['acct'] == it['exp'])
                t_eng = sum(e['amt'] for e in es_ if e['acct'] == A['DTL'] and '재측정' not in e['memo'])
                if not x_eng:
                    continue
                w.put(r, 1, c['name'])
                w.put(r, 2, it['item'])
                w.put(r, 3, P['label'])
                fput(w, r, 4, ppa_src(s, it['item'], 4), it['fvd'], '미완 working: PPA 상각', tol=0.001, num=True, fill=F_CALC)
                fput(w, r, 5, ppa_src(s, it['item'], 6), it['life'], '미완 working: PPA 상각', tol=0.001, num=True, fill=F_CALC)
                acq_d = D_(c['acq'])
                st_d = max(F0, acq_d)
                disp_d = D_(c.get('disp'))
                en_d = disp_d if (disp_d and F0 <= disp_d <= D_(P['date'])) else D_(P['date'])
                acq_ref = cox(s, 8)
                if acq_ref is not None:
                    w.put(r, 6, f'=MAX({_date_f(F0)},{acq_ref.f})', date=True)
                else:
                    w.put(r, 6, st_d, date=True)
                if disp_d and F0 <= disp_d <= D_(P['date']) and cox(s, 11) is not None:
                    w.put(r, 7, f'={cox(s, 11).f}', date=True)
                else:
                    w.put(r, 7, f'={_date_f(en_d)}', date=True)
                hf = half_x.f
                cum = min(it['life'], _am_v(acq_d, F0 - _dt.timedelta(days=1), half))
                if acq_ref is not None:
                    w.put(r, 8, f'=MIN(E{r},{_am_x(acq_ref.f, _date_f(F0 - _dt.timedelta(days=1)), hf)})', num=True, val=cum)
                else:
                    w.put(r, 8, cum, num=True, cat='미완 working: PPA 상각')
                mon = max(0, min(_am_v(st_d, en_d, half), it['life'] - cum))
                w.put(r, 9, f'=MAX(0,MIN({_am_x(f"F{r}", f"G{r}", hf)},E{r}-H{r}))', num=True, val=mon)
                a_fc = it['fvd'] * mon / it['life']
                w.put(r, 10, f'=D{r}*I{r}/E{r}', num=True, val=a_fc)
                if c['foreign']:
                    rx = rate_x(i, s, 'ra')
                    w.put(r, 11, '=' + rx.f, rate=True, val=rx.v)
                    ra_v = rx.v
                else:
                    w.put(r, 11, '=1', rate=True, val=1)
                    ra_v = 1
                fput(w, r, 12, X(f'ROUND(J{r}*K{r},0)', r0(a_fc * ra_v)), x_eng, '미완 working: PPA 상각', num=True, fill=F_CALC)
                tr_ = ppa_rate(i, s, it['item'])
                if tr_ is not None:
                    w.put(r, 13, '=' + tr_.f, pct=True, val=tr_.v)
                else:
                    w.put(r, 13, it['tax'], pct=True, cat='미완 working: PPA 상각')
                tv_ = tr_.v if tr_ is not None else it['tax']
                if c['foreign']:
                    tfx = X(f'ROUND(J{r}*M{r}*K{r},0)', r0(a_fc * tv_ * ra_v))
                else:
                    tfx = dtl_step(r, i, s, 15, 16, X(f'J{r}*M{r}', a_fc * tv_))
                fput(w, r, 14, tfx, t_eng, '미완 working: PPA 이연법인세',
                     num=True, fill=F_CALC)
                SCHED[(i, s, it['item'])] = r
                r += 1
    # 비상각 항목 실현(처분·판매): 실현액 = 차액 x 비율 누계 차이, 세효과는 같은 잔액식
    RSCH = {}           # (기간, 회사, 항목, 실현일) -> 행
    reals = []
    for i, P in enumerate(Ps):
        F0 = D_(P['fy_start'])
        for s in P['scope'][1:]:
            acq_d, disp_d = D_(co[s]['acq']), D_(co[s].get('disp'))
            en_d = disp_d if (disp_d and F0 <= disp_d <= D_(P['date'])) else D_(P['date'])
            for k, it in enumerate(meta['ppa'].get(s, [])):
                reals += [(i, P, s, k, it, d_, rr) for d_, rr in PREAL.get((s, it['item']), []) if max(F0, acq_d) <= d_ <= en_d]
    if reals:
        r += 1
        w.put(r, 1, 'PPA 실현(처분·판매)', bold=True)
        r += 1
        for j, h in enumerate(['종속기업', '항목', '기준일', '공정가치 차액(기능통화)', '실현일', '실현 비율', '직전 실현 비율 누계', '적용 환율',
                               '실현액(표시통화)', '세율', '세효과 대상 잔액(실현 전)', '세효과 대상 잔액(실현 후)', '세효과(표시통화)'], 1):
            w.put(r, j, h, hdr=True)
        r += 1
        for i, P, s, k, it, d_, rr in reals:
            c = co[s]
            cc = lambda j: ref(PPAt, r, j, PPAt)
            w.put(r, 1, c['name'])
            w.put(r, 2, it['item'])
            w.put(r, 3, P['label'])
            fv, tx, q_ = ppa_src(s, it['item'], 4), ppa_rate(i, s, it['item']), rl_x(i, s, k, it['item'], d_) or X('0', 0)
            w.put(r, 4, '=' + fv.f, num=True, fill=F_CALC, val=fv.v)
            w.put(r, 5, '=' + ref(names['SPPR'], rr, 3).f, date=True)
            w.put(r, 6, '=' + real_q(rr).f, pct=True, val=real_q(rr).v)
            w.put(r, 7, '=' + q_.f, pct=True, val=q_.v)
            rx = rate_x(i, s, 'ra') if c.get('foreign') else X('1', 1)
            w.put(r, 8, '=' + rx.f, rate=True, val=rx.v)
            w.put(r, 10, '=' + tx.f, pct=True, val=tx.v)
            if c.get('foreign'):
                xx, tt = (cc(4) * cc(6) * cc(8)).rnd(), (cc(4) * cc(10) * cc(6) * cc(8)).rnd()
            else:
                xx = (cc(4) * (cc(7) + cc(6))).rnd() - (cc(4) * cc(7)).rnd()
                tt = dtl_step(r, i, s, 11, 12, cc(4) * cc(6) * cc(10))
            w.put(r, 9, '=' + xx.f, num=True, fill=F_CALC, val=xx.v)
            w.put(r, 13, '=' + tt.f, num=True, fill=F_CALC, val=tt.v)
            RSCH[(i, s, it['item'], d_)] = r
            r += 1

    def rv_accts(i, s):
        """재구성 누적 변동 대상 계정(이익잉여금·OCI누계, 해외는 환산차이 계정 제외)."""
        aq = list(dict.fromkeys(q_ for _, q_ in AQ_ROWS.get(s, [])))
        return [a_ for a_ in eq_accts if acc[a_]['type'] in ('자본-이익잉여금', '자본-OCI누계') and ((s, a_, i) in BAL or a_ == RE_ or a_ in aq)
                and not (co[s].get('foreign') and a_ == CTA_)]

    def fxh_rows(s, a, upto=None, after=None):
        """자본 환율 이력 자본 증감 행 중 계정 a, 일자(연도 말) 범위 안. (기능통화 부호 합, 원화 부호 합)."""
        rs = [(rr, row) for rr, row in FXH.get(s, []) if _s(row[1]).replace(' ', '').startswith(('자본', '증감')) and _s(row[2]) == a
              and (upto is None or (_hist_d(row[3]) or upto) <= upto) and (after is None or (_hist_d(row[3]) or after) > after)]
        sg = SIGN[acc[a]['type']]
        if not rs:
            return X('0', 0), X('0', 0)
        return (xsum([ref(names['SFXH'], rr, 5) * sg for rr, _ in rs]),
                xsum([(ref(names['SFXH'], rr, 5) * sg * ref(names['SFXH'], rr, 6)).rnd() for rr, _ in rs]))

    def fxh_w(i, s, d):
        rv = rv_accts(i, s)
        num = xsum([fxh_rows(s, a_, upto=d)[0] for a_ in rv] or [X('0', 0)])
        den = xsum([eq_open_x(i, s, a_) - saq_x(s, a_) for a_ in rv] or [X('0', 0)])
        return num / den

    def fx_seg(i, s):
        """해외 첫 기간 전 지분변동 구간 원화 재료: 이벤트마다 기능통화 순자산(자본 변동 전), 이벤트일 환율, 환산차이 누계.
        이력 나눔(split 이력)이면 계정별 이벤트 전 원화를 이력 행으로, 아니면 원화 누적 변동 x 손익 비율."""
        sg_ = segs(i, s)
        fb = FXB.get((i, s))
        evr = rfx_of(i, s).get('events') or []
        if not sg_ or fb is None or rate_x(i, s, 'acq') is None:
            return None
        aq = list(dict.fromkeys(q_ for _, q_ in AQ_ROWS.get(s, [])))
        rv = rv_accts(i, s)
        if any(a_ not in fb['rows'] for a_ in rv):
            return None
        chg_k = {a_: ref(FXt, fb['rows'][a_], 8) - (saq_x(s, a_) * rate_x(i, s, 'acq')).rnd() for a_ in rv}
        hist_split = bool(evr) and evr[0].get('split') == '이력'
        h0 = xsum([(saq_x(s, a_) * rate_x(i, s, 'acq')).rnd() for a_ in aq] or [X('0', 0)])
        na0 = -xsum([saq_x(s, a_) for a_ in aq] or [X('0', 0)])
        dfc = -xsum([eq_open_x(i, s, a_) - saq_x(s, a_) for a_ in rv] or [X('0', 0)])
        out, cum_fc, cum_kk, prev_d = [], X('0', 0), X('0', 0), None
        for j, g in enumerate(sg_):
            if g['ev'] is None:
                out.append(dict(cta=cta_open_x(i, s), seg={a_: (fxh_rows(s, a_, after=prev_d)[1] if hist_split else None) for a_ in rv}))
                break
            rr, row = g['ev']
            d_ = _dd(row[1])
            Re = ref(names['SEV'], rr, 9)
            nafc = na0 + g['w1'] * dfc + cum_fc
            if hist_split:
                cum_a = {a_: fxh_rows(s, a_, upto=d_)[1] for a_ in rv}
                seg = {a_: fxh_rows(s, a_, upto=d_, after=prev_d)[1] for a_ in rv}
            else:
                cum_a = {a_: g['w1'] * chg_k[a_] for a_ in rv}
                seg = {a_: None for a_ in rv}
            h_e = h0 + xsum(list(cum_a.values()) or [X('0', 0)]) + cum_kk
            cta_e = -(nafc * Re) - h_e
            kk = (ev_k(rr, row) * Re).rnd()
            out.append(dict(Re=Re, nafc=nafc, cta=cta_e, cum_a=cum_a, seg=seg, kk=kk))
            cum_fc = cum_fc + ev_k(rr, row)
            cum_kk = cum_kk - kk
            prev_d = d_
        return dict(sg=sg_, out=out, chg_k=chg_k)

    def segs(i, s):
        """첫 기간 전 지분변동이 있는 국내 종속기업의 재구성 구간: 시작·종료일, 손익 비율 누계(전, 후), 그 구간 지분율, 구간 끝 이벤트 행."""
        F0, acq_d = D_(Ps[i]['fy_start']), D_(co[s]['acq'])
        one = _dt.timedelta(days=1)
        evs = ev_rows(s, None, F0 - one, CAPITAL + ('BUY', 'SELL'))
        if not evs or cox(s, 8) is None:
            return []
        sv, af, N = names['SEV'], cox(s, 8).f, max((F0 - acq_d).days, 1)
        W_ = [X('0', 0)]
        evr = rfx_of(i, s).get('events') or []
        for q_, (rr, row) in enumerate(evs):
            if filled('SEV', rr, 10):
                x = ref(sv, rr, 10)
            elif co[s].get('foreign') and q_ < len(evr) and evr[q_].get('w_src') == '자본 환율 이력':
                x = fxh_w(i, s, _dd(row[1]))       # 자본 환율 이력의 이벤트 전 기능통화 증감 / 누적 변동
            else:
                x = X(f'MAX(0,{ref(sv, rr, 2).f}-{af})/{N}', max(0, (_dd(row[1]) - acq_d).days) / N)
            W_.append(x if x.v >= W_[-1].v else W_[-1])
        W_.append(X('1', 1))
        out, st = [], (acq_d, af)
        for j in range(len(evs) + 1):
            last = j == len(evs)
            d_ = None if last else _dd(evs[j][1][1])
            df = None if last else ref(sv, evs[j][0], 2).f
            out.append(dict(st=st, en=(F0 - one, _date_f(F0 - one)) if last else (d_ - one, f'{df}-1'), w0=W_[j], w1=W_[j + 1],
                            p=ref(sv, evs[-1][0], 5) if last else ref(sv, evs[j][0], 4), ev=None if last else evs[j]))
            st = (d_, df)
        return out
    RSEG = {}           # (기간, 회사) -> [(구간 번호, 항목, 행)]
    rsg = [(i, P, s) for i, P in enumerate(Ps) for s in P['scope'][1:] if prev_fy(i) is None and not co[s].get('foreign')
           and any(it['amort'] and it['life'] for it in meta['ppa'].get(s, []))
           and any(e['blk'] == s and e['sec'] == '개시' and e['kind'] == '지분변동' and e['memo'].startswith('개시(재구성)') for e in P['entries'])]
    if rsg:
        r += 1
        w.put(r, 1, 'PPA 상각 재구성(첫 기간 전, 지분변동 구간별)', bold=True)
        r += 1
        for j, h in enumerate(['종속기업', '항목', '기준일', '공정가치 차액(기능통화)', '내용연수(월)', '구간 시작일', '구간 종료일', '직전 누적 개월',
                               '구간 개월', '상각액', '세율', '세효과 대상 잔액(상각 전)', '세효과 대상 잔액(상각 후)', '세효과'], 1):
            w.put(r, j, h, hdr=True)
        r += 1
        for i, P, s in rsg:
            its = meta['ppa'].get(s, [])
            parts = [ppa_src(s, y['item'], 4) * ppa_tax(s, y['item']) if ppa_src(s, y['item'], 4) is not None else None for y in its]
            if any(x_ is None for x_ in parts):
                continue
            rest, cumr, cumv = xsum(parts), {}, {}
            for j, g in enumerate(segs(i, s)):
                for it in its:
                    if not it['amort'] or not it['life']:
                        continue
                    k_ = it['item']
                    mon = max(0, min(_am_v(g['st'][0], g['en'][0], half), it['life'] - cumv.get(k_, 0)))
                    if not mon:
                        continue
                    cc = lambda j_: ref(PPAt, r, j_, PPAt)
                    w.put(r, 1, co[s]['name'])
                    w.put(r, 2, k_)
                    w.put(r, 3, f'개시 {P["label"]}')
                    w.put(r, 4, '=' + ppa_src(s, k_, 4).f, num=True, fill=F_CALC, val=it['fvd'])
                    w.put(r, 5, '=' + ppa_src(s, k_, 6).f, num=True, fill=F_CALC, val=it['life'])
                    w.put(r, 6, '=' + g['st'][1], date=True)
                    w.put(r, 7, '=' + g['en'][1], date=True)
                    w.put(r, 8, f'=H{cumr[k_]}+I{cumr[k_]}' if k_ in cumr else '=0', num=True, val=cumv.get(k_, 0))
                    w.put(r, 9, f'=MAX(0,MIN({_am_x(f"F{r}", f"G{r}", half_x.f)},E{r}-H{r}))', num=True, val=mon)
                    w.put(r, 10, f'=ROUND(D{r}*I{r}/E{r},0)', num=True, fill=F_CALC, val=r0(it['fvd'] * mon / it['life']))
                    w.put(r, 11, '=' + ppa_tax(s, k_).f, pct=True, val=ppa_tax(s, k_).v)
                    w.put(r, 12, '=' + rest.f, num=True, fill=F_CALC, val=rest.v)
                    post = cc(12) - cc(4) * cc(9) / cc(5) * cc(11)
                    w.put(r, 13, '=' + post.f, num=True, fill=F_CALC, val=post.v)
                    rest = cc(13)
                    tt = cc(12).rnd() - rest.rnd()
                    w.put(r, 14, '=' + tt.f, num=True, fill=F_CALC, val=tt.v)
                    cumr[k_], cumv[k_] = r, cumv.get(k_, 0) + mon
                    RSEG.setdefault((i, s), []).append((j, k_, r))
                    r += 1
    # 영업권 상각 스케줄(일반기업회계기준): 영업권(기능통화) = 취득일 영업권 / 취득일 환율, 내용연수 = 회사 시트(년) x 12
    GSCHED = {}
    gsplit = {}
    GWR = {}
    grows = []
    for i, P in enumerate(Ps):
        for s in P['scope'][1:]:
            g = P['info'][s].get('gw')
            es_ = [e for e in P['entries'] if e['blk'] == s and e['kind'] == '영업권상각' and e['sec'] == '당기' and e['acct'] != A['GW']
                   and re.search(r'영업권 상각 [\d.]+개월$', e['memo'])]
            if g and g.get('life_m') and es_ and s in ACQ:
                grows.append((i, P, s, g, sum(e['amt'] for e in es_)))
    if grows:
        r += 1
        w.put(r, 1, '영업권 상각 스케줄', bold=True)
        r += 1
        hd = ['종속기업', '기준일', '영업권(기능통화)', '내용연수(월)', '상각 시작일', '상각 종료일', '기초 누적 개월', '당기 개월',
              '기초 누적 상각(기능통화)', '당기 상각(기능통화)', '적용 환율', '상각액(표시통화)']
        for i, P, s, g, x_eng in grows:
            ams = [e['amt'] for e in P['entries'] if e['blk'] == s and e['kind'] == '영업권상각' and e['sec'] == '당기' and e['acct'] != A['GW']]
            evs_ = sorted([(rr, row) for rr, row in EVR.get(s, []) if D_(P['fy_start']) <= _dd(row[1]) <= D_(P['date'])
                           and _s(row[2]) in ('일부처분', '추가취득')], key=lambda x: _dd(x[1][1]))
            if len(ams) == 2 and evs_ and not co[s].get('foreign'):
                gsplit[(i, s)] = (evs_[0][0], evs_[0][1], ams)
        if gsplit:
            hd += ['이벤트 전 개월', '이벤트 전 상각(기능통화)', '이벤트 전 상각액', '이벤트 후 개월', '이벤트 후 상각액']
        for j, h in enumerate(hd, 1):
            w.put(r, j, h, hdr=True)
        r += 1
        for i, P, s, g, x_eng in grows:
            c = co[s]
            F0 = D_(P['fy_start'])
            acq_d = D_(c['acq'])
            yearly = g.get('basis') == '연할'
            sm = g.get('sm') or 1
            a_start = _dt.date(acq_d.year if acq_d.month >= sm else acq_d.year - 1, sm, 1) if yearly else acq_d
            st_d = F0 if F0 > acq_d else a_start
            en_d = D_(P['date'])
            disp_d = D_(c.get('disp'))
            en_f = _date_f(en_d)
            if disp_d and F0 <= disp_d <= en_d:
                en_d = disp_d
                en_f = cox(s, 11).f if cox(s, 11) is not None else _date_f(en_d)
            a_ = ACQ[s]
            w.put(r, 1, c['name'])
            w.put(r, 2, P['label'])
            gk = ref(PPAt, a_['nci'] + 1, 3) / ref(PPAt, a_['rate'], 4)
            pro_ = (i, s) in gsplit and bool(g.get('eqtx'))
            if pro_:
                # 일부처분 영업권 처분비율 제거(일반기준 선택값): 영업권(기능통화) = 취득 영업권 x 지분율(후) / 지분율(전)
                er0 = gsplit[(i, s)][0]
                kq = ref(names['SEV'], er0, 5) / ref(names['SEV'], er0, 4)
                gk = gk * kq
            fput(w, r, 3, gk, g['gw_fc'], '미완 working: 영업권 상각', tol=0.01, blank0=False, num=True, fill=F_CALC)
            ly = cox(s, 20)
            fput(w, r, 4, (ly * 12) if ly is not None else None, g['life_m'], '미완 working: 영업권 상각 개월', tol=0.001, blank0=False,
                 num=True, fill=F_CALC)
            acq_ref = cox(s, 8)
            astart_f = (f'DATE(YEAR({acq_ref.f})-IF(MONTH({acq_ref.f})<{sm},1,0),{sm},1)' if yearly else acq_ref.f) if acq_ref else None
            if astart_f:
                w.put(r, 5, f'=IF({_date_f(F0)}>{acq_ref.f},{_date_f(F0)},{astart_f})', date=True)
            else:
                w.put(r, 5, st_d, date=True)
            w.put(r, 6, f'={en_f}', date=True)
            hf = half_x.f
            cum = min(g['life_m'], _am_v(a_start, F0 - _dt.timedelta(days=1), half)) if F0 > acq_d else 0
            if astart_f:
                w.put(r, 7, f'=IF({_date_f(F0)}>{acq_ref.f},MIN(D{r},{_am_x(astart_f, _date_f(F0 - _dt.timedelta(days=1)), hf)}),0)',
                      num=True, val=cum)
            else:
                w.put(r, 7, cum, num=True, cat='미완 working: 영업권 상각 개월')
            mon = max(0, min(_am_v(st_d, en_d, half), g['life_m'] - cum))
            w.put(r, 8, f'=MAX(0,MIN({_am_x(f"E{r}", f"F{r}", hf)},D{r}-G{r}))', num=True, val=mon)
            w.put(r, 9, f'=C{r}*G{r}/D{r}', num=True, val=g['gw_fc'] * cum / g['life_m'])
            w.put(r, 10, f'=C{r}*H{r}/D{r}', num=True, val=g['gw_fc'] * mon / g['life_m'])
            am, af = g['gw_fc'] * cum / g['life_m'], g['gw_fc'] * mon / g['life_m']
            if c['foreign']:
                rx = rate_x(i, s, 'ra')
                w.put(r, 11, '=' + rx.f, rate=True, val=rx.v)
                xx = X(f'ROUND(J{r}*K{r},0)', r0(af * rx.v))
            else:
                w.put(r, 11, '=1', rate=True, val=1)
                xx = X(f'ROUND(I{r}+J{r},0)-ROUND(I{r},0)', r0(am + af) - r0(am))
            if not pro_:
                fput(w, r, 12, xx, x_eng, '미완 working: 영업권 상각', num=True, fill=F_CALC)
            if (i, s) in gsplit:
                er_, erow_, ams = gsplit[(i, s)]
                evd = ref(names['SEV'], er_, 2).f
                m1 = X(f'MAX(0,MIN({_am_x(f"E{r}", f"({evd}-1)", hf)},D{r}-G{r}))', 0)
                m1.v = max(0, min(_am_v(st_d, _dd(erow_[1]) - _dt.timedelta(days=1), half), g['life_m'] - cum))
                w.put(r, 13, '=' + m1.f, num=True, val=m1.v)
                a1v = (g['gw_fc'] - am) * m1.v / (g['life_m'] - cum)
                if pro_:
                    kv = kq.v
                    a1v = a1v / kv
                    w.put(r, 14, f'=(C{r}-I{r})/{kq.w()}*M{r}/(D{r}-G{r})', num=True, val=a1v)
                    fput(w, r, 15, X(f'ROUND(I{r}/{kq.w()}+N{r},0)-ROUND(I{r}/{kq.w()},0)', r0(am / kv + a1v) - r0(am / kv)), ams[0],
                         '미완 working: 영업권 상각', num=True, fill=F_CALC)
                else:
                    w.put(r, 14, f'=(C{r}-I{r})*M{r}/(D{r}-G{r})', num=True, val=a1v)
                    fput(w, r, 15, X(f'ROUND(I{r}+N{r},0)-ROUND(I{r},0)', r0(am + a1v) - r0(am)), ams[0], '미완 working: 영업권 상각',
                         num=True, fill=F_CALC)
                m2v = max(0, min(_am_v(_dd(erow_[1]), en_d, half), g['life_m'] - cum - m1.v))
                w.put(r, 16, f'=MAX(0,MIN({_am_x(evd, f"F{r}", hf)},D{r}-G{r}-M{r}))', num=True, val=m2v)
                if pro_:
                    b1 = am + kv * a1v
                    a2v = (g['gw_fc'] - b1) * m2v / (g['life_m'] - cum - m1.v) if g['life_m'] - cum - m1.v else 0
                    nk = f'{kq.w()}*N{r}'
                    fput(w, r, 17, X(f'ROUND(I{r}+{nk}+(C{r}-I{r}-{nk})*P{r}/(D{r}-G{r}-M{r}),0)-ROUND(I{r}+{nk},0)',
                                     r0(b1 + a2v) - r0(b1)), ams[1], '미완 working: 영업권 상각', num=True, fill=F_CALC)
                else:
                    a2v = (g['gw_fc'] - am - a1v) * m2v / (g['life_m'] - cum - m1.v) if g['life_m'] - cum - m1.v else 0
                    fput(w, r, 17, X(f'ROUND(I{r}+N{r}+(C{r}-I{r}-N{r})*P{r}/(D{r}-G{r}-M{r}),0)-ROUND(I{r}+N{r},0)',
                                     r0(am + a1v + a2v) - r0(am + a1v)), ams[1], '미완 working: 영업권 상각', num=True, fill=F_CALC)
                if pro_:
                    # 당기 상각액 = 이벤트 전 + 이벤트 후
                    fput(w, r, 12, X(f'O{r}+Q{r}', r0(am / kv + a1v) - r0(am / kv) + r0(b1 + a2v) - r0(b1)), x_eng,
                         '미완 working: 영업권 상각', num=True, fill=F_CALC)
            GSCHED[(i, s)] = r
            r += 1
    gws = [(P, s, P['info'][s]['gw']) for P in Ps for s in P['scope'][1:] if P['info'][s].get('gw')]
    refs['gw'] = {}
    if gws:
        r += 1
        w.put(r, 1, '영업권 롤포워드', bold=True)
        r += 1
        ev_gw = any('eqtx' in g for _, _, g in gws)
        hd = ['종속기업', '기준일', '내용연수(월)', '누적 상각 개월', '기초', '취득', '상각', '손상', '환산', '처분'] + (['지분변동 제거'] if ev_gw else []) + ['기말']
        for j, h in enumerate(hd, 1):
            w.put(r, j, h, hdr=True)
        r += 1
        for P, s, g in gws:
            i = Ps.index(P)
            vals = [co[s]['name'], P['label'], g['life_m'], g['cum_m'], g['open'], g['acq'], -g['amort'], -g['imp'], g['fx'], -g['disp']]
            gw_ = dict(D=A['GW'], O=s)
            gr_ = GSCHED.get((i, s))
            c_x = d_x = None
            if gr_:
                c_x, d_x = ref(PPAt, gr_, 4, PPAt), ref(PPAt, gr_, 7, PPAt) + ref(PPAt, gr_, 8, PPAt)
            elif cox(s, 20) is not None and cox(s, 8) is not None and g.get('life_m'):
                # 상각이 끝났거나 당기 상각이 없는 영업권: 내용연수 = 회사 시트(년) x 12, 누적 개월 = 상각 시작일부터 기준일(처분일)까지, 내용연수 한도
                c_x = cox(s, 20) * 12
                acq_f = cox(s, 8).f
                sm = g.get('sm') or 1
                ast = f'DATE(YEAR({acq_f})-IF(MONTH({acq_f})<{sm},1,0),{sm},1)' if g.get('basis') == '연할' else acq_f
                dd = D_(co[s].get('disp'))
                en_f = cox(s, 11).f if (dd and D_(P['fy_start']) <= dd <= D_(P['date']) and cox(s, 11) is not None) else _date_f(D_(P['date']))
                d_x = X(f'MIN({c_x.f},{_am_x(ast, en_f, half_x.f)})', g.get('cum_m', 0))
                mv = min(g['life_m'], _am_v(_dt.date.fromisoformat(co[s]['acq']) if g.get('basis') != '연할' else
                         _dt.date(D_(co[s]['acq']).year - (1 if D_(co[s]['acq']).month < sm else 0), sm, 1),
                         dd if (dd and D_(P['fy_start']) <= dd <= D_(P['date'])) else D_(P['date']), half))
                d_x = X(d_x.f, mv)
            xs = [None, None, c_x, d_x, aj_sumifs(i, dict(gw_, S='개시')), aj_sumifs(i, dict(gw_, S='취득시점')),
                  aj_sumifs(i, dict(gw_, S='당기', M='영업권상각')),
                  aj_sumifs(i, dict(gw_, S='당기', M='수기조정')) + aj_sumifs(i, dict(gw_, S='당기', M='영업권손상')),
                  aj_sumifs(i, dict(gw_, S='당기', M='환산')), aj_sumifs(i, dict(gw_, S='처분'))]
            if ev_gw:
                vals.append(-g.get('eqtx', 0))
                xs.append(aj_sumifs(i, dict(gw_, S='당기', M='지분변동')))
            for j, v in enumerate(vals, 1):
                if j >= 3 and isinstance(v, (int, float)):
                    fput(w, r, j, xs[j - 1], v, '미완 working: 영업권 상각 개월' if j < 5 else '미완 working: 영업권 롤포워드',
                         num=True, fill=F_CALC if j >= 5 else None)
                else:
                    w.put(r, j, v)
            cc = CL(len(vals) + 1)
            w.put(r, len(vals) + 1, f'=SUM(E{r}:{CL(len(vals))}{r})', num=True, bold=True, exp=g['close'])
            x = refs['gw'].setdefault(P['k'], [[], 0])
            GWR[(i, s)] = (r, len(vals) + 1)
            x[0].append(f'{q("PPA")}!{cc}{r}')
            x[1] += g['close']
            r += 1
    # 관계기업 지분법(원가 장부, 국내, 공정가치 차액·미실현·처분·손실 배분 없음): 지분 순이익 + 투자차액 상각 = 지분법손익
    ASCB = {}
    AS_ROWS = {(_s(row[0]), _ival(row[1])): rr for rr, row in SR('SASC')}
    arows = []
    for i, P in enumerate(Ps):
        for a_, x in sorted((P.get('assoc') or {}).items()):
            ok = (x.get('basis') == 'cost' and not x.get('foreign') and not x.get('fv_items') and list(x.get('u') or [0, 0]) == [0, 0]
                  and not x.get('lost') and not x.get('disp') and not x.get('imp') and not x.get('rev') and not any(x.get('lti') or [0, 0])
                  and not x.get('lunrec') and x.get('holder') == meta['parent'] and (a_, i + 1) in AS_ROWS and cox(a_, 6) is not None
                  and cox(a_, 9) is not None and not any((x.get('parts') or {}).get(k_) for k_ in ('fv', 'u', 'bargain', 'excess_div'))
                  and not x.get('g_imp'))
            if ok:
                arows.append((i, P, a_, x))
    if arows:
        r += 1
        w.put(r, 1, '관계기업 지분법', bold=True)
        r += 1
        hd = ['관계기업', '기준일', '지분율', '당기순이익', '지분 순이익', '취득일 순자산', '투자차액', '내용연수(월)', '기초 누적 개월',
              '당기 개월', '투자차액 상각', '지분법손익', '수취 배당']
        for j, h in enumerate(hd, 1):
            w.put(r, j, h, hdr=True)
        r += 1
        sa = names['SASC']
        for i, P, a_, x in arows:
            rr_ = AS_ROWS[(a_, i + 1)]
            w.put(r, 1, x['name'])
            w.put(r, 2, P['label'])
            fput(w, r, 3, cox(a_, 6), x['p'], '미완 working: 지분법', tol=1e-9, blank0=False, pct=True)
            fput(w, r, 4, ref(sa, rr_, 4), x['ni'], '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
            nx = (ref(PPAt, r, 3, PPAt) * ref(PPAt, r, 4, PPAt)).rnd()
            fput(w, r, 5, nx, (x.get('parts') or {}).get('ni', 0), '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
            if AQ_ROWS.get(a_):
                na0 = xsum([ref(names['SAQ'], q_, 3) for q_, _ in AQ_ROWS[a_]])
            else:
                k0 = next((k for k, P_ in enumerate(Ps) if D_(P_['date']) >= D_(x['acq'])), 0)
                na0 = ref(sa, AS_ROWS.get((a_, k0 + 1), rr_), 3) - (ref(sa, AS_ROWS.get((a_, k0 + 1), rr_), 4)
                                                                     if D_(x['acq']) >= D_(Ps[k0]['fy_start']) else X('0', 0))
            fput(w, r, 6, na0, x.get('na0', 0), '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
            g0 = cox(a_, 9) - (ref(PPAt, r, 3, PPAt) * ref(PPAt, r, 6, PPAt))
            fput(w, r, 7, g0, x.get('g0', 0), '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
            pl_x = ref(PPAt, r, 5, PPAt)
            if x.get('gw_on') and x.get('life_m') and cox(a_, 20) is not None:
                fput(w, r, 8, cox(a_, 20) * 12, x['life_m'], '미완 working: 지분법', blank0=False, num=True)
                F0 = D_(P['fy_start'])
                acq_d = D_(x['acq'])
                hf = half_x.f
                st = acq_d if acq_d >= F0 else F0
                cm_v = 0 if acq_d >= F0 else min(months_between(acq_d, F0 - _dt.timedelta(days=1), half), x['life_m'])
                cm_f = '0' if acq_d >= F0 else f'MIN(H{r},{_mb_x(cox(a_, 8).f, _date_f(F0 - _dt.timedelta(days=1)), hf)})'
                w.put(r, 9, '=' + cm_f, num=True, val=cm_v)
                mon_v = max(0, min(months_between(st, D_(P['date']), half), x['life_m'] - cm_v))
                st_f = cox(a_, 8).f if acq_d >= F0 else _date_f(F0)
                w.put(r, 10, f'=MAX(0,MIN({_mb_x(st_f, _date_f(D_(P["date"])), hf)},H{r}-I{r}))', num=True, val=mon_v)
                gx = -(ref(PPAt, r, 7, PPAt) * ref(PPAt, r, 10, PPAt) / ref(PPAt, r, 8, PPAt)).rnd()
                fput(w, r, 11, gx, (x.get('parts') or {}).get('gw', 0), '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
                pl_x = pl_x + ref(PPAt, r, 11, PPAt)
            fput(w, r, 12, pl_x, x['pl'], '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
            r7 = IN['SASC'][rr_ - 3][6] if len(IN['SASC'][rr_ - 3]) > 6 else None
            if r7 not in (None, ''):
                dvx = ref(sa, rr_, 7)
            else:
                drs = [q_ for q_, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[1]) == a_ and _s(row[2]) in ('', x['holder'])]
                dvx = xsum([ref(names['SDV'], q_, 5) for q_ in drs])
            fput(w, r, 13, dvx, x.get('div', 0), '미완 working: 지분법', blank0=False, num=True, fill=F_CALC)
            ASCB[(i, a_)] = r
            r += 1
    w.widths({'A': 40, 'B': 18, 'C': 14, 'D': 20, 'E': 12, 'F': 13, 'G': 13, 'H': 12, 'I': 10, 'J': 18, 'K': 12, 'L': 18,
              'M': 10, 'N': 18})

    # ================================================================ 6. 비지배지분_working (순이익 몫 근거 포함)
    w = W(sh['NCI'], expect)
    NCIt = names['NCI']
    title_row(w, '비지배지분 롤포워드')
    r = 3
    refs['nci'] = {}
    NCIB = {}           # (기간, 회사) -> 행
    for i, P in enumerate(Ps):
        w.put(r, 1, P['label'], bold=True)
        r += 1
        hd = ['종속기업', '비지배율', '기초', '취득', '당기순이익 몫', '기타포괄손익 몫', '배당', '처분', '지분변동', '기말(롤포워드)', '재계산', '차이',
              '종속기업 순이익', '순이익 조정(PPA 상각, 상향 미실현)', '조정 후 순이익', '당기순이익 몫(재계산)']
        for j, h in enumerate(hd, 1):
            w.put(r, j, h, hdr=True)
        r += 1
        s0 = r
        jt = 0
        for s in P['scope'][1:]:
            ln = [e for e in P['entries'] if e['blk'] == s and e['acct'] == NCI_]
            g = lambda f: -sum(e['amt'] for e in ln if f(e))
            vals = [g(lambda e: e['sec'] == '취득시점'), g(lambda e: e.get('nci') == 'NI'),
                    g(lambda e: e.get('nci') == 'OCI'), g(lambda e: e.get('nci') == 'DIV'), g(lambda e: e.get('nci') == 'DISP'),
                    g(lambda e: e.get('nci') == 'EQTX')]
            tot = -sum(e['amt'] for e in ln)
            w.put(r, 1, co[s]['name'])
            n_eng = 1 - (P['info'][s].get('ev') or {}).get('p_end', 1 - co[s]['nci'])
            fput(w, r, 2, nci_x(s, i), n_eng, '미완 working: 비지배율', tol=1e-9, blank0=False, pct=True)
            crits = [dict(O=s, D=NCI_, S='취득시점'), dict(O=s, D=NCI_, Q='NI'), dict(O=s, D=NCI_, Q='OCI'),
                     dict(O=s, D=NCI_, Q='DIV'), dict(O=s, D=NCI_, Q='DISP'), dict(O=s, D=NCI_, Q='EQTX')]
            for j, (v, cr) in enumerate(zip(vals, crits), 4):
                x = -aj_sumifs(i, cr)
                fput(w, r, j, x, v, '미완 working: 비지배지분 롤포워드', num=True, fill=F_CALC)
            tx_ = -aj_sumifs(i, dict(O=s, D=NCI_))
            fput(w, r, 3, tx_ - xsum([ref(NCIt, r, j, NCIt) for j in range(4, 10)]), tot - sum(vals),
                 '미완 working: 비지배지분 롤포워드', num=True, fill=F_CALC)
            w.put(r, 10, f'=SUM(C{r}:I{r})', num=True, exp=tot)
            jt += tot
            w.put(r, 11, P['nci_exp'].get(s, 0), num=True, fill=F_CALC, cat='엔진 독립 재계산: 비지배지분')
            w.put(r, 12, f'=J{r}-K{r}', num=True, fill=F_CHK)
            inf = P['info'][s]
            if 'ni_adj' in inf:
                fput(w, r, 13, pl_ni_cell[(i, s)], inf['ni'], '미완 working: 비지배 순이익 근거', num=True, fill=F_CALC)
                xa = -aj_cells(i, dict(R=s))
                # 중간 지배기업: 하위 종속기업에서 받은 배당은 연결 안 내부 이익이라 비지배 배분 순이익에서 뺀다
                drx = [ref(names['SDV'], rr, 5) for rr, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[2]) == s
                       and _s(row[1]) in P['scope'] and _s(row[1]) != meta['parent']]
                if drx:
                    xa = xa - xsum(drx)
                fput(w, r, 14, xa, inf['ni_adj'] - inf['ni'], '미완 working: 비지배 순이익 근거', num=True, fill=F_CALC)
                w.put(r, 15, f'=M{r}+N{r}', num=True, val=inf['ni_adj'])
                ne = neff_x(s, i)
                nx = ((ne if ne is not None else ref(NCIt, r, 2, NCIt)) * ref(NCIt, r, 15, NCIt)).rnd()
                x_eng = sum(e['amt'] for e in P['entries'] if e['blk'] == s and e['kind'] == '비지배지분' and e['acct'] == RE_
                            and e['sec'] != '개시' and '당기순이익 중 비지배 몫' in e['memo'])
                fput(w, r, 16, nx, x_eng, '미완 working: 비지배 순이익 근거', num=True, fill=F_CALC)
            NCIB[(i, s)] = r
            r += 1
        w.put(r, 1, '합계', bold=True)
        for j in range(3, 13):
            w.put(r, j, '=' + _sum(CL(j), s0, r - 1), num=True, bold=True)
        _rule(w.ws, r, 1, 16)
        refs['nci'][P['k']] = (f'{q("NCI")}!J{r}', jt)
        r += 1
        w.put(r, 1, '차이')
        w.put(r, 10, None, num=True, fill=F_CHK)
        NCIB[('diff', i)] = r
        r += 2
    nci_end = r
    w.widths({'A': 22, 'B': 10})
    for j in range(3, 17):
        w.ws.column_dimensions[CL(j)].width = 17

    UPR = {_s(row[0]): (rr, row) for rr, row in SR('SUP') if _s(row[0]) and hasattr(row[1], 'year')}

    def upe_x(no, i):
        """내부거래 유형자산 미실현: (G, 기초 누적 개월, 기말 누적 개월, 기초 실현, 기말 실현, 세율, new) 수식."""
        if no not in UPR:
            return None
        rr, row = UPR[no]
        sv = names['SUP']
        P = Ps[i]
        F0, d1 = D_(P['fy_start']), D_(P['date'])
        dd = _dd(row[1])
        L = _fnum(row[6])
        trd = _dd(row[18]) if len(row) > 19 and hasattr(row[18], 'year') and row[19] not in (None, '') and not L else None
        if trd is not None:
            L = _fnum(row[19])          # M21 대체 행: 대체일부터 대체 후 내용연수(20번째 칸)
        ext = _dd(row[12]) if len(row) > 12 and hasattr(row[12], 'year') else None      # 연결실체 밖 처분일
        buyer = _s(row[3])
        t = co_tax(buyer)
        if t is None:
            return None
        G = (ref(sv, rr, 5) - ref(sv, rr, 6)).rnd()
        z = X('0', 0)
        if not L:
            # 비상각 자산: 외부 처분 전 0, 처분 후 전액 실현
            gone = lambda d_: z if ext is None else G * X(f'IF({ref(sv, rr, 13).f}<={_date_f(d_)},1,0)', 1 if ext <= d_ else 0)
            new = dd >= F0
            x_o, x_k = z if new else gone(F0 - _dt.timedelta(days=1)), gone(d1)
            return dict(G=G, x_o=x_o, x_k=x_k, x_m=x_k, t=t, new=new, u_o=z if new else G - x_o, u_k=G - x_k)
        Lx = ref(sv, rr, 20 if trd is not None else 7)
        hf = half_x.f
        new = dd >= F0
        F1 = F0 - _dt.timedelta(days=1)
        # 상각 개시일(14번째 칸, 공란 = 거래일): 개월은 개시일부터. 대체 행은 대체일(19번째 칸)부터
        ds_v = _dd(row[13]) if len(row) > 13 and hasattr(row[13], 'year') else dd
        dx = ref(sv, rr, 14).f if ds_v is not dd else ref(sv, rr, 2).f
        if trd is not None:
            ds_v, dx = trd, ref(sv, rr, 19).f
        if ext is not None and not new and ext < F0:
            return dict(G=G, x_o=G, x_k=G, x_m=G, t=t, new=new, u_o=z, u_k=z)
        co_v = 0 if new else min(months_between(ds_v, F1, half), int(L))
        sold = ext is not None and max(dd, F0) <= ext <= d1 and co_v < int(L)
        en_f, en_v = (ref(sv, rr, 13).f, ext) if sold else (_date_f(d1), d1)
        cum_o = X('0', 0) if new else X(f'MIN({Lx.f},{_mb_x(dx, _date_f(F1), hf)})', co_v)
        st_f, st_v = (dx, ds_v) if (new or ds_v > F0) else (_date_f(F0), F0)
        mon_v = max(min(months_between(st_v, en_v, half), int(L) - co_v), 0)
        cum_k = cum_o + X(f'MAX(MIN({_mb_x(st_f, en_f, hf)},{Lx.f}-{cum_o.w()}),0)', mon_v)
        x_o = (G * cum_o / Lx).rnd()
        x_k = (G * cum_k / Lx).rnd()
        u_o = z if new else G - x_o
        if sold:            # 상각 실현은 처분일까지, 남은 미실현은 처분으로 전액 실현
            return dict(G=G, x_o=x_o, x_k=G, x_m=x_k, t=t, new=new, u_o=u_o, u_k=z)
        out_ = dict(G=G, x_o=x_o, x_k=x_k, x_m=x_k, t=t, new=new, u_o=u_o, u_k=G - x_k, trd=trd)
        rl_ = _fnum(row[14]) if len(row) > 14 and row[14] not in (None, '') else 0
        cc_ = _fnum(row[15]) if len(row) > 15 and row[15] not in (None, '') else 0
        if (rl_ and int(rl_) != int(L)) or cc_:
            # M20 추가 조정: 연결 잔여 내용연수 추가 상각 d, 자본화 부대비용 c 와 상각 취소 xc (consol_entries._ppe_x 와 같은 식)
            t_o = z if new else X(_mb_x(dx, _date_f(F1), hf), months_between(ds_v, F1, half))
            t_k = t_o + X(_mb_x(st_f, _date_f(d1), hf), months_between(st_v, d1, half))
            d_o = d_k = z
            if rl_ and int(rl_) != int(L):
                Rx, bv = ref(sv, rr, 15), ref(sv, rr, 6).rnd()
                dfn = lambda tt: ((bv * X(f'MIN({tt.f},{Rx.f})', min(tt.v, rl_)) / Rx).rnd()
                                  - (bv * X(f'MIN({tt.f},{Lx.f})', min(tt.v, L)) / Lx).rnd())
                d_o, d_k = (z if new else dfn(t_o)), dfn(t_k)
            c_o = c_k = xc_o = xc_k = z
            if cc_:
                cd_v = (_dd(row[17]) if len(row) > 17 and hasattr(row[17], 'year') else ds_v)
                cd_f = ref(sv, rr, 18).f if cd_v is not ds_v else dx
                cap_o, cap_k = cd_v < F0, cd_v <= d1
                Cx = ref(sv, rr, 16).rnd()
                tco = X(f'MIN({Lx.f},{_mb_x(cd_f, _date_f(F1), hf)})', min(months_between(cd_v, F1, half), int(L))) if cap_o else z
                st2_f, st2_v = (_date_f(F0), F0) if cap_o else (cd_f, cd_v)
                tck = X(f'MIN({tco.w()}+{_mb_x(st2_f, _date_f(d1), hf)},{Lx.f})',
                        min(tco.v + months_between(st2_v, d1, half), int(L))) if cap_k else z
                if cap_o:
                    c_o, xc_o = Cx, (Cx * tco / Lx).rnd()
                if cap_k:
                    c_k, xc_k = Cx, (Cx * tck / Lx).rnd()
            out_.update(d_o=d_o, d_k=d_k, c_o=c_o, c_k=c_k, xc_o=xc_o, xc_k=xc_k, cap_new=bool(cc_) and not cap_o and cap_k,
                        u_ob=out_['u_o'], u_o=out_['u_o'] + d_o + c_o - xc_o, u_k=out_['u_k'] + d_k + c_k - xc_k)
        return out_

    def nax_parts(s_, i):
        """기간 i 기말 연결상 순자산 구성(순자산, 공정가치 차액 순액, 상향 미실현 세후) 수식."""
        P = Ps[i]
        c = co[s_]
        if c.get('foreign'):
            fb = FXB.get((i, s_))
            nax = xsum([ref(FXt, rr, 6) for aa, rr in (fb or {}).get('rows', {}).items()
                        if acc.get(aa, {}).get('type') in ('자산', '부채')]) if fb else None
        else:
            nax = xsum([(bal_x(s_, aa, i)) for aa in meta['acc_order'] if acc[aa]['type'] in ('자산', '부채') and (s_, aa, i) in BAL])
        its = meta['ppa'].get(s_, [])
        pac = sorted({x_['acct'] for x_ in its} | {x_['accum'] for x_ in its if x_['accum']}) + ([A['DTL']] if its else [])
        fv = xsum([aj_cells(i, dict(O=s_, M=k_, D=a_)) for k_ in ('투자자본상계', 'PPA상각', '환산', 'PPA실현') for a_ in pac
                   if any(L['e']['blk'] == s_ and L['e']['kind'] == k_ and L['e']['acct'] == a_ for L in LINES[i])])
        uac = sorted({L['e']['acct'] for L in LINES[i] if L['up'] == s_ and acc.get(L['e']['acct'], {}).get('type') == '자산'})
        up = -xsum([aj_cells(i, dict(U=s_, D=a_)) for a_ in uac] or [X('0', 0)])
        for no_, (q_, row_) in UPR.items():
            if _s(row_[2]) == s_ and D_(P['date']) >= _dd(row_[1]):
                u_ = upe_x(no_, i)
                if u_ is None:
                    up = X(up.f, float('nan'))
                    continue
                up = up + u_['u_k'] - (u_['u_k'] * u_['t']).rnd()
        return nax, fv, up

    if _AMU[0] == '반월':
        # 개월 수가 0.5 단위: 개월 열만 소수 한 자리로 표시
        mcol = set()
        for row_ in sh['PPA'].iter_rows():
            if isinstance(row_[0].value, str) and row_[0].value in ('종속기업', '관계기업'):
                mcol = {c_.column for c_ in row_ if isinstance(c_.value, str) and c_.value.endswith('개월')}
            elif row_[0].value is None:
                mcol = set()
            else:
                for c_ in row_:
                    if c_.column in mcol and c_.value is not None:
                        c_.number_format = '#,##0.0'
    # ================================================================ 투자 일시적차이(외부차이) 근거: 7. 이연법인세_working 오른쪽(M열부터)
    def ro_x(i, s):
        """첫 기간 재구성 환율(환율 시트 개시환율). 국내는 1."""
        return rate_x(i, s, 'ro') if co[s].get('foreign') else X('1', 1)

    def cta_open_x(i, s):
        """첫 기간 재구성 기초 환산차이 = -(기초 순자산 x 개시환율 + 자본 역사적 원화 합계). 전기 이월이면 이월 상태 값."""
        fb = FXB.get((i, s))
        if fb is None or not co[s].get('foreign'):
            return None
        if i == 0 and cst_x(f'subs|{s}|cta') is not None:
            return cst_x(f'subs|{s}|cta')
        eqr = [rr for aa, rr in fb['rows'].items() if acc.get(aa, {}).get('type', '').startswith('자본')]
        return -(((-xsum([ref(FXt, rr, 7) for rr in eqr])) * ro_x(i, s)).rnd()) - xsum([ref(FXt, rr, 8) for rr in eqr])

    def eq_open_x(i, s, a):
        """첫 기간 재구성 기초 자본(기능통화 부호 금액) = 기준일 잔액 - 당기 배당(이익잉여금)."""
        gv = [rr for rr, aa in AQ_ROWS.get(s, []) if aa == a and filled('SAQ', rr, 5)]
        if gv:
            x = xsum([ref(names['SAQ'], rr, 5) for rr in gv])
            return x if SIGN[acc[a]['type']] > 0 else -x
        b = bal_x(s, a, i)
        if b is None:
            b = X('0', 0)
        if a in rfx_of(i, s).get('open_less', {}):
            b = b + xsum([ev_k(rr_, row_) for rr_, row_ in ev_rows(s, D_(Ps[i]['fy_start']), D_(Ps[i]['date']), CAPITAL)])
        if a == RE_:
            rows_ = [rr for rr, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[1]) == s and common_div(row)]
            if rows_:
                dv = xsum([ref(names['SDV'], rr, 4) for rr in rows_])
                if co[s].get('foreign'):
                    dv = dv / rate_x(i, s, 'ra')
                b = b - dv
        return b

    def has_state(i, s):
        return prev_fy(i) is None and any(k_.startswith(f'subs|{s}|eq_hist|') for k_ in CSTR)

    def eq_now_x(i, s, a):
        """종속기업 자본 계정 a 의 기준일 표시통화 부호 금액(해외는 환산 working 역사적 금액)."""
        if co[s].get('foreign'):
            rows_ = TRC.get((i, s, a))
            return xsum([ref(FXt, q_, 6) for q_ in rows_]) if rows_ else X('0', 0)
        return bal_x(s, a, i) or X('0', 0)

    def eq_was_x(i, s, a):
        """종속기업 자본 계정 a(이익잉여금 밖)의 기초 표시통화 부호 금액. 당기 취득이면 취득일 금액."""
        pi = prev_fy(i)
        acq_in = D_(co[s]['acq']) >= D_(Ps[i]['fy_start'])
        if co[s].get('foreign'):
            if a == CTA_:
                if acq_in:
                    return X('0', 0)
                if pi is not None and TRC.get((pi, s, CTA_)):
                    return ref(FXt, TRC[(pi, s, CTA_)][0], 6)
                return cta_open_x(i, s)
            rr = ((FXB.get((i, s)) or {}).get('rows') or {}).get(a)
            return ref(FXt, rr, 8) if rr is not None else X('0', 0)
        if acq_in:
            return saq_x(s, a)
        if pi is not None and s in Ps[pi]['tr']:
            return bal_x(s, a, pi) or X('0', 0)
        if has_state(i, s):
            return cst_x(f'subs|{s}|eq_hist|{a}') or X('0', 0)
        return eq_open_x(i, s, a)
    eq_accts = [a_ for a_ in meta['acc_order'] if acc[a_]['type'].startswith('자본') and a_ != NCI_]
    UPO = re.compile(r'^(\S+)에서 (\S+)로 기초 재고 미실현이익 실현')

    def nax_open_x(i, s):
        """기초(당기 취득이면 취득일) 연결상 순자산 = 자본 + 공정가치 차액 순액 - 상향 미실현(세후)."""
        acq_in = D_(co[s]['acq']) >= D_(Ps[i]['fy_start'])
        if acq_in and not co[s].get('foreign'):
            na = -xsum([saq_x(s, a_) for a_ in dict.fromkeys(a for _, a in AQ_ROWS.get(s, []))] or [X('0', 0)])
        elif co[s].get('foreign'):
            rows_ = [rr for a_, rr in (FXB.get((i, s)) or {}).get('rows', {}).items() if a_ in eq_accts]
            cta = X('0', 0) if acq_in else eq_was_x(i, s, CTA_)
            if cta is None or not rows_:
                return None
            na = -xsum([ref(FXt, rr, 8) for rr in rows_]) - cta
        elif has_state(i, s):
            na = -xsum([cst_x(k_) for k_ in CSTR if k_.startswith(f'subs|{s}|eq_hist|')])
        else:
            na = -xsum([eq_open_x(i, s, a_) for a_ in eq_accts if (s, a_, i) in BAL or a_ == RE_])
        its = meta['ppa'].get(s, [])
        pac = {x_['acct'] for x_ in its} | {x_['accum'] for x_ in its if x_['accum']} | ({A['DTL']} if its else set())
        fv = aj_lines([L for L in LINES[i] if L['e']['blk'] == s and L['e']['acct'] in pac and L['e']['sec'] in ('개시', '취득시점')
                       and L['e']['kind'] in ('투자자본상계', 'PPA상각', '환산', '측정기간조정')])
        up = X('0', 0)
        if not acq_in:
            up = aj_lines([L for L in LINES[i] if L['e']['kind'] == '미실현재고' and L['e']['sec'] == '당기' and not is_pl(L['e']['acct'])
                           and (UPO.match(L['J']['memo'] or '') or [None, ''])[1] == s])
            for no_, (_, row_) in UPR.items():
                if _s(row_[2]) == s:
                    u_ = upe_x(no_, i)
                    up = up + u_['u_o'] - (u_['u_o'] * u_['t']).rnd() if u_ is not None else X(up.f, float('nan'))
        return na + fv - up

    OBB = {}
    wo = W(sh['DT'], expect)
    DTt = names['DT']
    obl = [(i, P, s_) for i, P in enumerate(Ps) for s_ in P['scope'][1:] if co[s_].get('ob') and (P['info'][s_].get('ob'))
           and not (co[s_].get('disp') and D_(P['fy_start']) <= D_(co[s_]['disp']) <= D_(P['date']))]
    if obl:
        c0 = 13
        wo.put(3, c0, '투자 일시적차이 이연법인세', bold=True)
        hd = ['종속기업', '기준일', '지분율', '순자산', '공정가치 차액 순액', '상향 미실현(세후)', '영업권', '장부금액', '세무기준액', '세율',
              '이연법인세(부호)', '기초', '지배 기타포괄손익 변동', '기타포괄손익 세효과']
        for j, h in enumerate(hd):
            wo.put(4, c0 + j, h, hdr=True)
        r = 5
        cx = lambda j: ref(DTt, r, c0 + j, DTt)
        for i, P, s_ in obl:
            ob = P['info'][s_]['ob']
            c = co[s_]
            wo.put(r, c0, c['name'])
            wo.put(r, c0 + 1, P['label'])
            px = eff_x(s_, i)
            if px is not None:
                wo.put(r, c0 + 2, '=' + px.f, pct=True, val=px.v)
            nax, fv, up = nax_parts(s_, i)
            if nax is not None:
                wo.put(r, c0 + 3, '=' + nax.f, num=True, fill=F_CALC, val=nax.v)
            wo.put(r, c0 + 4, '=' + fv.f, num=True, fill=F_CALC, val=fv.v)
            wo.put(r, c0 + 5, '=' + up.f, num=True, fill=F_CALC, val=up.v)
            gw = aj_cells(i, dict(O=s_, D=A['GW']))
            wo.put(r, c0 + 6, '=' + gw.f, num=True, fill=F_CALC, val=gw.v)
            cax = (cx(2) * (cx(3) + cx(4) - cx(5))).rnd() + cx(6) if (nax is not None and px is not None) else None
            fput(wo, r, c0 + 7, cax, ob['ca'], '미완 working: 투자 일시적차이', num=True, fill=F_CALC, blank0=False)
            bx = cox(s_, 16) if (cox(s_, 16) is not None and cox(s_, 16).v == cox(s_, 16).v and IN['SCO'][CO_ROW[s_] - 3][15] not in (None, '')) else cox(s_, 9)
            fput(wo, r, c0 + 8, bx, ob['base'], '미완 working: 투자 일시적차이', num=True, fill=F_CALC, blank0=False)
            rt = cox(s_, 17) if (s_ in CO_ROW and len(IN['SCO'][CO_ROW[s_] - 3]) > 16 and IN['SCO'][CO_ROW[s_] - 3][16] not in (None, '')) \
                else co_tax(meta['parent'])
            rt = tax_row(s_, i + 1, 4) or rt
            fput(wo, r, c0 + 9, rt, ob['rate'], '미완 working: 투자 일시적차이', tol=1e-9, pct=True, blank0=False)
            fput(wo, r, c0 + 10, -((cx(7) - cx(8)) * cx(9)).rnd(), ob['target'], '미완 working: 투자 일시적차이', num=True, fill=F_CALC,
                 blank0=False)
            op = aj_cells(i, dict(O=s_, M='외부차이이연법인세', S='개시', D=A['DTL'])) + aj_cells(i, dict(O=s_, M='외부차이이연법인세', S='개시', D=A['DTA']))
            fput(wo, r, c0 + 11, op, ob['open'], '미완 working: 투자 일시적차이', num=True, fill=F_CALC, blank0=False)
            ov = (P['info'][s_].get('oci_parent') or {}).get(CTA_)
            if ov is not None and c.get('foreign') and (i, s_, CTA_) in TRC:
                pi = prev_fy(i)
                acq_in = D_(c['acq']) >= D_(P['fy_start'])
                dcx = ref(FXt, TRC[(i, s_, CTA_)][0], 6)
                if not acq_in:
                    dcx = dcx - (ref(FXt, TRC[(pi, s_, CTA_)][0], 6) if pi is not None and (pi, s_, CTA_) in TRC else (cta_open_x(i, s_) or X('0', float('nan'))))
                vx = -(dcx + aj_cells(i, dict(O=s_, D=CTA_, S='당기', M='<>외부차이이연법인세')))
                fput(wo, r, c0 + 12, vx, ov, '미완 working: 투자 일시적차이', num=True, fill=F_CALC, blank0=False)
                fput(wo, r, c0 + 13, (cx(9) * cx(12)).rnd(), r0(ob['rate'] * ov), '미완 working: 투자 일시적차이', num=True, fill=F_CALC, blank0=False)
            OBB[(i, s_)] = r
            r += 1
        for j in range(14):
            wo.ws.column_dimensions[CL(c0 + j)].width = 16

    # ================================================================ 지분변동 근거: 6. 비지배지분_working 아래
    nb = lambda v: v not in (None, '')
    EVB = {}
    EVKS = {}             # 기간 -> 자본 변동 이벤트(유상증자 등) 근거 행
    sev = names.get('SEV')
    evl = [(i, P, s_, e) for i, P in enumerate(Ps) for s_ in P['scope'][1:]
           for e in ((P['info'][s_].get('ev') or {}).get('events') or [])] if sev else []
    if evl:
        wv = W(sh['NCI'], expect)
        r = nci_end + 1
        wv.put(r, 1, '지분변동 근거', bold=True)
        r += 1
        hd = ['종속기업', '기준일', '이벤트일', '유형', '지분율(전)', '지분율(후)', '기초 순자산(연결상)', '기말 순자산(연결상)', '배당',
              '당기 변동', '손익 비율', '이벤트 전 배당', '이벤트일 순자산', '비지배지분 조정', '대가(수취 +)', '투자주식 변동', '처분손익',
              '영업권 비지배 대체', '종속기업 자본 변동']
        for j, h in enumerate(hd, 1):
            wv.put(r, j, h, hdr=True)
        r += 1
        cv = lambda j: ref(NCIt, r, j, NCIt)
        KS = {'유상증자': 1, '증자': 1, '유상감자': -1, '감자': -1, '자기주식취득': -1, '자기주식처분': 1}
        CS = {'추가취득': -1, '일부처분': 1, '유상증자': -1, '증자': -1, '유상감자': 1, '감자': 1, '자기주식취득': 1, '자기주식처분': -1}
        for i, P, s_, e in evl:
            X_ = P['info'][s_]['ev']
            k_i = X_['events'].index(e)
            k_n = len(X_['events'])
            ed = D_(e['date'])
            hit = [(rr, row) for rr, row in EVR.get(s_, []) if _dd(row[1]) == ed and _s(row[2]) == e['type']]
            rr, row = hit[0] if hit else (None, None)
            c = co[s_]
            F0, d1 = D_(P['fy_start']), D_(P['date'])
            wv.put(r, 1, c['name'])
            wv.put(r, 2, P['label'])
            if rr is None:
                wv.put(r, 3, ed, date=True)
                wv.put(r, 4, e['type'])
            else:
                wv.put(r, 3, '=' + ref(sev, rr, 2).f, date=True)
                wv.put(r, 4, '=' + ref(sev, rr, 3).f)
            fput(wv, r, 5, ref(sev, rr, 4) if rr else None, e['p0'], '미완 working: 지분변동', tol=1e-9, pct=True, blank0=False)
            fput(wv, r, 6, ref(sev, rr, 5) if rr else None, e['p1'], '미완 working: 지분변동', tol=1e-9, pct=True, blank0=False)
            pi = prev_fy(i)
            caps = any(x_['type'] in KS for x_ in X_['events'])
            nxo = None
            if pi is not None and s_ in Ps[pi]['scope'] and D_(c['acq']) < F0:
                pa = nax_parts(s_, pi)
                nxo = pa[0] + pa[1] - pa[2] if pa[0] is not None else None
            else:
                nxo = nax_open_x(i, s_)
            fput(wv, r, 7, nxo, X_['nax']['open'], '미완 working: 지분변동', num=True, fill=F_CALC, blank0=False)
            pa = nax_parts(s_, i)
            nxe = (pa[0] + pa[1] - pa[2]) if pa[0] is not None else None
            fput(wv, r, 8, nxe, X_['nax']['end'], '미완 working: 지분변동', num=True, fill=F_CALC, blank0=False)
            drs = [(q_, rw) for q_, rw in SR('SDV') if _ival(rw[0]) == i + 1 and _s(rw[1]) == s_ and common_div(rw)]
            dx = xsum([ref(names['SDV'], q_, 4) for q_, _ in drs]) if drs else X('0', 0)
            dv_eng = X_['nax']['flow'] - X_['nax']['end'] + X_['nax']['open'] + sum(x_.get('K', 0) for x_ in X_['events'])
            if drs or abs(dv_eng) > 0.5:
                fput(wv, r, 9, dx if drs else None, dv_eng, '미완 working: 지분변동', num=True, fill=F_CALC)
            # 종속기업 자본 변동(유상증자·감자·자기주식) = ROUND(|금액| x 부호 x 환율)
            if e['type'] in KS and rr is not None:
                kr_ = ref(sev, rr, 9) if nb(row[8]) else (rate_x(i, s_, 'ra') if c.get('foreign') else None)
                kx = X(f'ABS({ref(sev, rr, 8).f})', abs(_fnum(row[7]) or 0)) * X(str(KS[e['type']]), KS[e['type']])
                fput(wv, r, 19, (kx * kr_ if kr_ is not None else kx).rnd(), e.get('K', 0), '미완 working: 지분변동', num=True, fill=F_CALC)
            ksum = f'-SUM(S{r - k_i}:S{r - k_i + k_n - 1})' if caps else ''
            wv.put(r, 10, f'=H{r}-G{r}+I{r}{ksum}', num=True, val=X_['nax']['flow'])
            if rr is not None:
                acq_d = D_(c['acq'])
                st = acq_d if acq_d >= F0 else F0
                N = (d1 - st).days + 1
                wf = f"IF({ref(sev, rr, 10).f}=\"\",MAX(0,C{r}-{_date_f(st)})/{N},{ref(sev, rr, 10).f})"
                wv.put(r, 11, '=' + wf, num=False, val=e['w'])
            else:
                wv.put(r, 11, e['w'], cat='미완 working: 지분변동')
            dbx = [ref(names['SDV'], q_, 4) for q_, rw in drs if nb(rw[8]) and _dd(rw[8]) < ed]
            if dbx:
                wv.put(r, 12, '=' + xsum(dbx).f, num=True, val=xsum(dbx).v)
            nae = cv(7) + cv(11) * cv(10) - (cv(12) if dbx else X('0', 0))
            if caps and k_i:
                nae = nae + X(f'SUM(S{r - k_i}:S{r - 1})', sum(x_.get('K', 0) for x_ in X_['events'][:k_i]))
            fput(wv, r, 13, nae, e['na_e'], '미완 working: 지분변동', tol=1, num=True, fill=F_CALC, blank0=False)
            m_k = (cv(13) + cv(19)) if e['type'] in KS else cv(13)
            fput(wv, r, 14, ((X('1', 1) - cv(6)) * m_k - (X('1', 1) - cv(5)) * cv(13)).rnd(), e['d_nci'], '미완 working: 지분변동',
                 num=True, fill=F_CALC)
            sg = CS.get(e['type'])
            cpx = (ref(sev, rr, 6) if sg > 0 else -ref(sev, rr, 6)) if (rr is not None and sg) else None
            fput(wv, r, 15, cpx, e['cash_p'], '미완 working: 지분변동', num=True, fill=F_CALC)
            dvx = None
            if rr is not None and nb(row[10]):
                dvx = ref(sev, rr, 11)
            elif rr is not None and e['type'] == '일부처분' and len(row) > 32 and nb(row[32]):
                dvx = (ref(sev, rr, 33) - cv(15)).rnd()
            elif e['type'] != '일부처분':
                dvx = -cv(15)
            elif e['type'] == '일부처분' and cox(s_, 9) is not None and not any(
                    _dd(rw[1]) < ed and _s(rw[2]) in ('추가취득', '일부처분') for _, rw in EVR.get(s_, [])):
                dvx = -(cox(s_, 9) * (cv(5) - cv(6)) / cv(5)).rnd()
            fput(wv, r, 16, dvx, e['dinv'], '미완 working: 지분변동', num=True, fill=F_CALC)
            fput(wv, r, 17, (cv(15) + cv(16)).rnd(), e['gain'], '미완 working: 지분변동', num=True, fill=F_CALC)
            if e.get('gw_nci'):
                gx = None
                if (i, s_) in gsplit and e['type'] == '일부처분':
                    bk = aj_cells(i, dict(O=s_, D=A['GW'], S='개시')) + aj_cells(i, dict(O=s_, D=A['GW'], S='취득시점')) \
                        - ref(PPAt, GSCHED[(i, s_)], 15)
                    gx = (bk * (cv(5) - cv(6)) / cv(5)).rnd()
                fput(wv, r, 18, gx, e['gw_nci'], '미완 working: 지분변동', num=True, fill=F_CALC)
            EVB.setdefault((i, s_), []).append((ed, r))
            if e['type'] in KS and e.get('cash') not in ('N', False):
                EVKS.setdefault(i, []).append(r)
            r += 1
        for j in range(3, 20):
            wv.ws.column_dimensions[CL(j)].width = 17

    # ================================================================ 4. 연결조정분개 (근거 셀 참조, 대차 차액 plug)
    w = W(sh['AJ'], expect)
    title_row(w, '연결조정분개')
    hd = ['BS/PL', '구분(시점태그)', '적요', '계정과목', '차변', '대변', '보조메모', '조정유형', '분개번호', '당기손익 효과',
          '자본변동 구분', '현금흐름 구분', '조정 구분', '기준일', '블록', '이월 키', '비지배 구분', '순이익 조정', '시점', '이연법인세 구분', '미실현 판매회사', '기타포괄손익 구분']
    cell_of = lambda Ln: f'{"E" if Ln["e"]["amt"] > 0 else "F"}{Ln["r"]}'
    lx = lambda Ln: ref(AJt, Ln['r'], 5 if Ln['e']['amt'] > 0 else 6, AJt)          # 줄 금액(양수) 참조
    lsx = lambda Ln: lx(Ln) if Ln['e']['amt'] > 0 else -lx(Ln)                         # 부호 금액(차변 +)
    # --- 원천 행 색인
    ICB = {}
    for rr, row in SR('SICB'):
        ICB.setdefault((_ival(row[0]), f'{_s(row[1])} 채권 / {_s(row[4])} 채무 상계 {_s(row[7])}'.strip()), []).append((rr, row))
    ICP = {}
    for rr, row in SR('SICP'):
        ICP.setdefault((_ival(row[0]), f'{_s(row[1])} 수익 / {_s(row[4])} 비용 상계 {_s(row[7])}'.strip()), []).append((rr, row))
    UI = {}
    for rr, row in SR('SUI'):
        UI[(_ival(row[0]), _s(row[1]), _s(row[2]), _s(row[5]), _s(row[6]))] = (rr, row)
    DV = {}
    for rr, row in SR('SDV'):
        if common_div(row):
            DV.setdefault((_ival(row[0]), _s(row[1])), []).append(rr)
    used = set()
    tax_x = co_tax
    eo = {id(e): k for P in Ps for k, e in enumerate(P['entries'])}
    eng_order = lambda J: sorted(J['lines'], key=lambda L_: eo[id(L_['e'])])      # 엔진이 분개를 만든 순서(표시는 차변 먼저)
    JS = list({id(Ln['J']): Ln['J'] for Ln in JL}.values())
    JN = {id(J_): n_ for n_, J_ in enumerate(JS)}
    nth = lambda J, f: [id(J2) for J2 in JS if J2['i'] == J['i'] and J2['blk'] == J['blk'] and J2['sec'] == J['sec'] and f(J2)].index(id(J))

    def ui_items(J):
        """재고 미실현 분개 줄을 거래(재고 계정 x 원가 계정)별로 나눈다: (첫 줄, 상대 줄, 세효과 두 줄).
        같은 회사 쌍에 재고 계정이 여럿이면 적요가 같아 한 분개로 묶이고, 이익률이 음수면 차변·대변이 뒤집힌다."""
        ls, out, n = eng_order(J), [], 0
        while n + 1 < len(ls):
            it = dict(a=ls[n], b=ls[n + 1], tax=None)
            n += 2
            if n + 1 < len(ls) and ls[n]['e']['acct'] == A['DTA'] and ls[n + 1]['e']['acct'] == A['TAX']:
                it['tax'] = (ls[n], ls[n + 1])
                n += 2
            out.append(it)
        return out
    UI_MEMO = re.compile(r'^(\S+)에서 (\S+)로 (기말|기초) 재고 미실현이익')
    UIC = {}            # (기간, 판매, 매입, 재고 계정, 원가 계정) -> 기말 제거 분개의 재고 줄
    for J_ in JS:
        m_ = UI_MEMO.match(J_['memo'] or '')
        if m_ and m_.group(3) == '기말' and J_['kind'] == '미실현재고' and J_['sec'] == '당기':
            for it_ in ui_items(J_):
                UIC[(J_['i'], m_.group(1), m_.group(2), it_['b']['e']['acct'], it_['a']['e']['acct'])] = it_['b']

    def d_ic(J, P, i):
        """내부 채권채무·수익비용 상계: 줄 금액 = 입력 행 금액."""
        out = {}
        e0 = J['lines'][0]['e']
        if e0.get('ic') == 'REV':
            # 전기 채권채무 차이를 손익 계정으로 옮긴 몫의 이월(개시: 이익잉여금 줄) 과 환입(당기: 검토 계정 줄) = 전기 내부거래차이 행 금액
            memo0 = J['memo'][3:-len(' 이월 및 환입')] if J['memo'].startswith('전기 ') and J['memo'].endswith(' 이월 및 환입') else None
            a0 = RE_ if J['sec'] == '개시' else IC_DIFF_BS
            for Ln in J['lines']:
                e = Ln['e']
                if memo0 is None or e['acct'] != a0:
                    continue
                for rr, row in ict_rows('SIXD', i - 1):
                    if (('SIXD-REV', rr) in used or _s(row[1]).replace(' ', '') != '채권채무'
                            or f'{_s(row[2])} / {_s(row[3])} 내부거래 차이 정리({_s(row[5])}) {_s(row[8])}'.strip() != memo0):
                        continue
                    x = ref(names['SIXD'], rr, 5).rnd()
                    if abs(x.v - e['amt']) > 0.5:
                        continue
                    used.add(('SIXD-REV', rr))
                    out[id(Ln)] = x
                    break
            return out
        lx_ = next((Ln for Ln in J['lines'] if Ln['e'].get('ic') == 'EXP'), None)
        if lx_ is not None:
            e0 = lx_['e']
            # 내부거래차이 시트 행: 조정 계정 줄 = 차이 금액(채권채무 +, 수익비용 -), 검토 계정 줄은 대차 차액
            for rr, row in ict_rows('SIXD', i):
                if f'{_s(row[2])} / {_s(row[3])} 내부거래 차이 정리({_s(row[5])}) {_s(row[8])}'.strip() != J['memo'] or ('SIXD', rr) in used:
                    continue
                sg = 1 if _s(row[1]).replace(' ', '') == '채권채무' else -1
                x = ref(names['SIXD'], rr, 5).rnd()
                if abs(x.v * sg - e0['amt']) > 0.5:
                    continue
                used.add(('SIXD', rr))
                out[id(lx_)] = x if sg > 0 else -x
                break
            return out
        src, key = (ICB, 'SICB') if e0.get('ic') == 'BS' else (ICP, 'SICP')
        rows_ = src.get((i + 1, J['memo']), [])
        for Ln in J['lines']:
            e = Ln['e']
            if e.get('ic') not in ('BS', 'PL'):
                continue
            if e.get('ic') == 'BS':
                col, acol = (7, 6) if e['amt'] > 0 else (4, 3)       # 차변 = 채무, 대변 = 채권
            else:
                col, acol = (4, 3) if e['amt'] > 0 else (7, 6)       # 차변 = 수익, 대변 = 비용
            for rr, row in rows_:
                if (key, rr, col) in used or _s(row[acol - 1]) != e['acct'] or r0(_fnum(row[col - 1])) != abs(e['amt']):
                    continue
                used.add((key, rr, col))
                x = ref(names[key], rr, col).rnd()
                out[id(Ln)] = x if e['amt'] > 0 else -x
                break
        return out

    def d_div(J, P, i):
        """종속기업 배당: 배당금수익 = 지배기업 수취액, 이익잉여금 = 지급 총액(배당 입력 행)."""
        s = J['blk']
        rows_ = DV.get((i + 1, s), [])
        if not rows_:
            return {}
        Dp = xsum([ref(names['SDV'], rr, 5) for rr in rows_]).rnd()
        Dt = xsum([ref(names['SDV'], rr, 4) for rr in rows_]).rnd()
        out = {}
        for Ln in J['lines']:
            e = Ln['e']
            if e['acct'] == RE_ and e['amt'] < 0:
                out[id(Ln)] = -Dt
            elif e['amt'] > 0 and (e['sub'] == '지배기업 배당금수익 제거' or e['sub'].startswith('연결실체 내 수취 배당금수익 제거')):
                out[id(Ln)] = Dp
        return out

    def d_ui(J, P, i):
        """재고 미실현이익: 기말 = 내부재고 x 이익률(입력 행), 기초 = 전기 기말 분개(이월 상태, 입력 기초값), 세효과 = 매입회사 세율."""
        m_ = UI_MEMO.match(J['memo'] or '')
        if not m_:
            return {}
        seller, buyer, kind = m_.groups()
        out, tx, pi = {}, tax_x(buyer), prev_fy(i)
        for it in ui_items(J):
            a_, b_ = it['a'], it['b']
            if kind == '기말':
                inv, cogs, t_ = b_['e']['acct'], a_['e']['acct'], tx
                row = UI.get((i + 1, seller, buyer, inv, cogs))
                u = ((ref(names['SUI'], row[0], 4) * ref(names['SUI'], row[0], 5)).rnd()
                     - (ref(names['SUI'], row[0], 10).rnd() if filled('SUI', row[0], 10) else X('0', 0))) if row else None
            else:
                inv, cogs, t_ = a_['e']['acct'], b_['e']['acct'], tx
                key = f'{seller}|{buyer}|{inv}|{cogs}'
                row = UI.get((i + 1, seller, buyer, inv, cogs))
                if pi is not None and (pi, seller, buyer, inv, cogs) in UIC:
                    u = -lsx(UIC[(pi, seller, buyer, inv, cogs)])
                elif pi is None and f'un_inv|{key}' in CSTR:
                    u, t_ = cst_x(f'un_inv|{key}'), cst_x(f'un_tax|inv|{key}') or tx
                else:
                    u = (cell_x('SUI', row[0], 8).rnd() - cell_x('SUI', row[0], 11).rnd()) if row else None
            if u is None:
                continue
            out[id(a_)] = u
            out[id(b_)] = -lsx(a_)
            if it['tax'] and t_ is not None:
                d_, x_ = it['tax']
                tv = (lsx(a_) * t_).rnd()
                out[id(d_)] = tv if kind == '기말' else -tv
                out[id(x_)] = -lsx(d_)
        return out

    def nci_open_x(s, i):
        """기초 비지배율: 기초 전 마지막 지분변동 후, 없으면 첫 지분변동 전 지분율, 그것도 없으면 회사 시트."""
        if s in OWN:
            return nci_x(s, i)
        ev = ev_last(s, i, strict=True)
        evs = ev_rows(s, None, None, CAPITAL + ('BUY', 'SELL'))
        e = ref(names['SEV'], ev[0], 5) if ev else ref(names['SEV'], evs[0][0], 4) if evs else cox(s, 6)
        return X('1', 1) - e if e is not None else None

    def d_ui_open(J, P, i):
        """첫 기간 기초 재고 미실현이익(입력값): 미실현 재고 시트 기초 칸, 세효과 = 매입회사 세율, 비지배 배분 = 판매회사 비지배율."""
        memo = J['memo'] or ''
        m_ = UI_MEMO.match(memo)
        if not m_ or '(입력값)' not in memo:
            return {}
        seller, buyer, _ = m_.groups()
        ls, out, tx = eng_order(J), {}, tax_x(buyer)
        if memo.endswith('비지배 배분'):
            # 바로 앞 분개(같은 거래의 기초 제거)의 마지막 이익잉여금 줄 x 판매회사 비지배율
            n = JN[id(J)] - 1
            re_l = next((L for L in reversed(eng_order(JS[n])) if L['e']['acct'] == RE_), None) if n >= 0 else None
            nx = nci_open_x(seller, i)
            if re_l is None or nx is None:
                return {}
            y = (nx * lsx(re_l)).rnd()
            return {id(Ln): (y if Ln['e']['acct'] == NCI_ else -y) for Ln in ls}
        rows_ = {}
        for k_, (rr, _) in UI.items():
            if k_[:3] == (i + 1, seller, buyer) and filled('SUI', rr, 8):
                rows_.setdefault(k_[3], []).append(rr)
        grp = []
        for Ln in ls:
            if Ln['e']['acct'] in (RE_, A['DTA']):
                grp.append(Ln)
                continue
            rr = rows_[Ln['e']['acct']].pop(0) if rows_.get(Ln['e']['acct']) else None
            if rr is not None and tx is not None:
                out[id(Ln)] = -(ref(names['SUI'], rr, 8).rnd() - cell_x('SUI', rr, 11).rnd())
                tv = (-lsx(Ln) * tx).rnd()
                for L2 in grp:
                    out[id(L2)] = tv if L2['e']['acct'] == A['DTA'] else -lsx(Ln) - tv
            grp = []
        return out

    # --- 내부 대손충당금·사채·리스
    SICAK = {}
    for rr, row in SR('SICA'):
        SICAK[(_ival(row[0]), (_s(row[1]), _s(row[2]), _s(row[3]), _s(row[6])))] = rr
    ict_rows = lambda key, i: [(rr, row) for rr, row in SR(key) if _ival(row[0]) == i + 1]

    def guar_do_x(i, rr, row):
        """내부보증 기초 이연법인세: 입력 칸, 공란이면 직전 기간 같은 보증번호 행 기말, 그것도 없으면 이월 상태, 없으면 기말과 같음."""
        if filled('SIGU', rr, 16):
            return ref(names['SIGU'], rr, 16).rnd()
        pi = prev_fy(i)
        if pi is not None:
            hit = next((q_ for q_, rw in ict_rows('SIGU', pi) if _s(rw[1]) == _s(row[1])), None)
            if hit is not None:
                return cell_x('SIGU', hit, 15).rnd()
        elif cst_x(f'ic_guar_dt|{_s(row[1])}') is not None:
            return cst_x(f'ic_guar_dt|{_s(row[1])}').rnd()
        return cell_x('SIGU', rr, 15).rnd()

    def lease_lr_x(i, rr, row):
        """리스제공자 기초 누적 리스수익: 입력 칸, 공란이면 직전 기간 누적(이월 상태)."""
        if filled('SILS', rr, 16):
            return ref(names['SILS'], rr, 16).rnd()
        if _dd(row[2]) >= D_(Ps[i]['fy_start']):
            return X('0', 0)
        pi = prev_fy(i)
        if pi is None:
            return cst_x(f'ic_lease_lr|{_s(row[1])}') or X('0', 0)
        q_ = next(((r2, w2) for r2, w2 in ict_rows('SILS', pi) if _s(w2[1]) == _s(row[1])), None)
        return lease_lr_x(pi, *q_) + cell_x('SILS', q_[0], 11).rnd() if q_ else X('0', 0)

    def d_ict(J, P, i):
        """내부 채권 대손충당금, 내부 사채 의제상환, 내부 리스: 입력 행 금액. 개시·비지배 배분 포함."""
        memo, out, ls = J['memo'] or '', {}, eng_order(J)
        share = memo.endswith(' 비지배 배분')
        base = memo[:-len(' 비지배 배분')] if share else memo
        z, pi, F0 = X('0', 0), prev_fy(i), D_(P['fy_start'])
        at = [0]

        def give(pairs):
            """(계정, 식) 을 엔진 줄 순서로 배정. 금액 0 인 식은 엔진이 줄을 만들지 않는다."""
            for a_, x_ in pairs:
                if x_ is None or not x_.v:
                    continue
                k = next((q_ for q_ in range(at[0], len(ls)) if ls[q_]['e']['acct'] == a_), None)
                if k is not None:
                    out[id(ls[k])] = x_
                    at[0] = k + 1

        def split(items):
            """비지배 배분: 귀속 회사별 개시 이익잉여금 몫 x 비지배율."""
            for c_, x_ in items:
                n_ = nci_x(c_, i) if c_ != meta['parent'] and c_ in co else None
                if n_ is not None:
                    y = (n_ * x_).rnd()
                    give([(NCI_, y), (RE_, -y)])
        if J['kind'] == '내부충당금':
            keys = [tuple(k_.split('|')[1:]) for k_ in CSTR if k_.startswith('ic_allow|')] if pi is None else [
                k_[1] for k_ in SICAK if k_[0] == pi + 1]
            keys = [k_ for k_ in dict.fromkeys(keys + [k_[1] for k_ in SICAK if k_[0] == i + 1])
                    if base.startswith(f'{k_[0]} 내부 채권({k_[1]}) 대손충당금 제거')]
            for k_ in keys:
                rr = SICAK.get((i + 1, k_))
                if rr is not None and filled('SICA', rr, 6):
                    xo = ref(names['SICA'], rr, 6).rnd()
                elif pi is not None:
                    xo = cell_x('SICA', SICAK[(pi + 1, k_)], 5).rnd() if (pi + 1, k_) in SICAK else z
                else:
                    xo = (cst_x('ic_allow|' + '|'.join(k_)) or z).rnd()
                d_ = (cell_x('SICA', rr, 5).rnd() if rr is not None else z) - xo
                if share:
                    split([(k_[0], -xo)])
                else:
                    give([(k_[2], xo), (RE_, -xo)] if J['sec'] == '개시' else [(k_[2], d_), (k_[3], -d_)])
        elif J['kind'] == '내부사채':
            for rr, row in ict_rows('SIBD', i):
                if f'{_s(row[1])} {_s(row[4])} 보유 {_s(row[3])} 발행 사채 의제상환 {_s(row[16])}'.strip() != base:
                    continue
                c_ = lambda j: cell_x('SIBD', rr, j).rnd()
                B, C_, IE, IR = c_(7), c_(9), c_(11), c_(13)
                plug, new = -(B - C_ + IR - IE), _dd(row[2]) >= F0
                if share:
                    split([] if new else [(_s(row[3]), plug)])
                elif J['sec'] == '개시':
                    give([(RE_, plug), (_s(row[5]), -plug)])
                else:
                    give([(_s(row[5]), B if new else B + plug), (_s(row[7]), -C_), (_s(row[11]), IR), (_s(row[9]), -IE)]
                         + ([(_s(row[15]) or '사채상환손익', plug)] if new else []))
        elif J['kind'] == '내부보증':
            for rr, row in ict_rows('SIGU', i):
                if f'{_s(row[1])} {_s(row[2])} 보증 {_s(row[3])} 금융보증 제거 {_s(row[16]) if len(row) > 16 else ""}'.strip() != base:
                    continue
                c_ = lambda j: cell_x('SIGU', rr, j).rnd()
                L_, R_, G_, PA, SE, D = c_(6), c_(8), c_(10), c_(12), c_(14), c_(15)
                D_o = guar_do_x(i, rr, row)
                xx = -(L_ - R_ + G_ - PA - SE - D_o)
                dta = A['DTA'] if ((D.v if D.v else D_o.v) >= 0) else A['DTL']
                if share:
                    split([(_s(row[2]), -(L_ - R_ + G_ - D_o)), (_s(row[3]), PA + SE)])
                elif J['sec'] == '개시':
                    give([(RE_, xx), (_s(row[4]), -xx)])
                else:
                    give([(_s(row[4]), L_ + xx), (_s(row[6]), -R_), (_s(row[8]), G_), (_s(row[10]), -PA), (_s(row[12]), -SE),
                          (dta, -D), (A['TAX'], D - D_o)])
        else:
            for rr, row in ict_rows('SILS', i):
                if f'{_s(row[1])} {_s(row[3])} 제공 {_s(row[4])} 이용 내부 리스 제거 {_s(row[16])}'.strip() != base:
                    continue
                c_ = lambda j: cell_x('SILS', rr, j).rnd()
                ROU, LL, LR, Dep, Int = c_(7), c_(9), c_(11), c_(13), c_(15)
                xx = ROU + Dep + Int - LL - LR
                if share:
                    lr_ = lease_lr_x(i, rr, row)
                    split([(_s(row[3]), lr_), (_s(row[4]), xx - lr_)])
                elif J['sec'] == '개시':
                    give([(RE_, xx), (_s(row[7]), -xx)])
                else:
                    give([(_s(row[7]), LL + xx), (_s(row[5]), -ROU), (_s(row[9]), LR), (_s(row[11]), -Dep), (_s(row[13]), -Int)])
        return out
    man_used = set()

    def d_man(J, P, i):
        """수기조정: 입력 행 차변 - 대변."""
        out = {}
        for Ln in eng_order(J):
            e = Ln['e']
            for rr, row in SR('SMAN'):
                b_ = _s(row[1]) if _s(row[1]) in co else '공통'
                if rr in man_used or _ival(row[0]) != i + 1 or b_ != J['blk'] or _s(row[3]) != _s(J['memo']) or _s(row[4]) != e['acct']:
                    continue
                d_, c_ = cell_x('SMAN', rr, 7), cell_x('SMAN', rr, 8)
                x = (d_ - c_ if d_.v and c_.v else d_ if not c_.v else -c_).rnd()
                if x.v == e['amt']:
                    man_used.add(rr)
                    out[id(Ln)] = x
                    break
        return out

    def acx_x(s):
        """자본화된 취득관련원가 = 취득대가 시트 구성 행 합계."""
        rows_ = [rr for rr, row in SR('SCNS') if _s(row[0]) == s and _s(row[1]).replace(' ', '').startswith('취득관련원가')]
        return xsum([cell_x('SCNS', rr, 3) for rr in rows_]).rnd() if rows_ else None

    def acx_paid(s):
        """취득관련원가 중 취득 회계연도 현금 지급액(취득대가 시트 끝 칸). 공란이면 None."""
        rows_ = [rr for rr, row in SR('SCNS') if _s(row[0]) == s and _s(row[1]).replace(' ', '').startswith('취득관련원가') and filled('SCNS', rr, 8)]
        return xsum([cell_x('SCNS', rr, 8) for rr in rows_]).rnd() if rows_ else None

    def d_acx(J, P, i):
        """취득관련원가 비용 처리: 취득대가 시트 금액."""
        x = acx_x(J['blk'])
        return {} if x is None else {id(Ln): (x if Ln['e']['amt'] > 0 else -x) for Ln in J['lines']}

    def d_imp(J, P, i):
        """영업권 손상차손: 입력 행 기능통화 금액(해외는 x 평균환율)."""
        s = J['blk']
        rr = next((rr for rr, row in SR('SGWI') if _s(row[0]) == s and _ival(row[1]) == i + 1), None)
        if rr is None:
            return {}
        x = cell_x('SGWI', rr, 3)
        x = (x * rate_x(i, s, 'ra')).rnd() if co[s].get('foreign') else x.rnd()
        return {id(Ln): (-x if Ln['e']['acct'] == A['GW'] else x) for Ln in J['lines']}

    def d_imp_open(J, P, i):
        """첫 기간 전 영업권 손상 누계: 영업권손상 시트 기준일 번호 0 행 x 개시환율."""
        s = J['blk']
        rr = next((rr for rr, row in SR('SGWI') if _s(row[0]) == s and filled('SGWI', rr, 2) and _ival(row[1]) == 0), None)
        if rr is None or ro_x(i, s) is None:
            return {}
        x = (cell_x('SGWI', rr, 3) * ro_x(i, s)).rnd()
        return {id(Ln): (-x if Ln['e']['acct'] == A['GW'] else x) for Ln in J['lines']}

    def d_ob_open(J, P, i):
        """투자 일시적차이 이연법인세 전기말 잔액: 회사 시트 입력 칸. 기타포괄손익 인식분은 기타포괄손익누계 계정 비율로 나눈다."""
        s, rr = J['blk'], CO_ROW.get(J['blk'])
        if rr is None:
            return {}
        v, q_ = cell_x('SCO', rr, 26).rnd(), cell_x('SCO', rr, 27).rnd()
        ol = [Ln for Ln in J['lines'] if acc.get(Ln['e']['acct'], {}).get('type') == '자본-OCI누계']
        out = {id(Ln): (-v if Ln['e']['acct'] == A['DTL'] else v - q_) for Ln in J['lines'] if Ln not in ol}
        if len(ol) == 1:
            out[id(ol[0])] = q_
        elif ol:
            o_ = {id(Ln): eq_open_x(i, s, Ln['e']['acct']) - saq_x(s, Ln['e']['acct']) for Ln in ol}
            for Ln in ol[:-1]:
                out[id(Ln)] = (q_ * o_[id(Ln)] / xsum(list(o_.values()))).rnd()
            out[id(ol[-1])] = q_ - xsum([lsx(Ln) for Ln in ol[:-1]])
        return out

    def d_net(J, P, i):
        """같은 회사 법인세 자산·부채 상계 표시: 작은 쪽 금액."""
        m_ = re.search(r'^(.*) (이연법인세|당기법인세) 자산·부채 상계 표시$', J['memo'] or '')
        x = next((c for c in P['scope'] if m_ and co[c]['name'] == m_.group(1) and (J['blk'] == c or c == meta['parent'])), None)
        if x is None:
            return {}

        def own(a_):
            b_ = bal_x(x, a_, i) or X('0', 0)
            return (b_ * rate_x(i, x, 'rc')).rnd() if co[x].get('foreign') else b_.rnd()
        if m_.group(2) == '당기법인세':
            net_ = meta.get('tax_net') or {}
            va, vb = own(net_.get('cta')), -own(net_.get('ctl'))
        else:
            ob_ = '외부차이이연법인세'
            who = lambda L: meta['parent'] if L['e']['kind'] == ob_ or L['e']['blk'] not in co else L['e']['blk']
            part = lambda a_: aj_lines([L for L in LINES[i] if L['e']['acct'] == a_ and L['e']['kind'] not in ('미실현재고', '미실현유형자산', J['kind'])
                                        and who(L) == x])
            inv = aj_lines([L for L in LINES[i] if L['e']['acct'] == A['DTA'] and L['e']['kind'] == '미실현재고' and L['e']['sec'] == '당기'
                            and '기말 재고 미실현이익' in (L['J']['memo'] or '')
                            and (re.search(r'에서 (\S+)로', L['J']['memo'] or '') or [None, None])[1] == x])
            ups = []
            for no_, (_, row_) in UPR.items():
                if _s(row_[3]) == x and _dd(row_[1]) <= D_(P['date']):
                    u_ = upe_x(no_, i)
                    ups.append((u_['u_k'] * u_['t']).rnd() if u_ is not None else X('0', float('nan')))
            va = own(A['DTA']) + part(A['DTA']) + inv + xsum(ups or [X('0', 0)])
            vb = -(own(A['DTL']) + part(A['DTL']))
        t = X(f'MIN({va.f},{vb.f})', min(va.v, vb.v))
        return {id(Ln): (t if Ln['e']['amt'] > 0 else -t) for Ln in J['lines']}

    def d_sep(J, P, i):
        """지배기업 별도 손상차손(환입) 되돌림: 지배기업 손상 손익 계정 잔액, 재구성 기초는 기준일 누계 - 당기."""
        s, rr, par = J['blk'], CO_ROW.get(J['blk']), meta['parent']
        row = IN['SCO'][rr - 3] if rr else []
        acct, contra = [_s(row[c_ - 1]) if len(row) >= c_ else '' for c_ in (24, 25)]
        if not acct:
            return {}
        x = (bal_x(par, acct, i) or X('0', 0)).rnd()
        if J['sec'] == '개시':
            cum = -(bal_x(par, contra, i) or X('0', 0)).rnd() if contra else (cox(s, 9) - (bal_x(par, co[s]['inv_acct'], i) or X('0', 0))).rnd()
            x = cum - x
        hit = contra or co[s]['inv_acct']
        return {id(Ln): (x if Ln['e']['acct'] == hit else -x) for Ln in J['lines']}

    def d_recl(J, P, i):
        """자본 내부 대체: 자본-기타 계정 변동(기말 - 기초, 재구성은 기초 - 취득일)을 되돌리고 이익잉여금은 대차 차액."""
        s, out = J['blk'], {}
        for Ln in J['lines']:
            a_ = Ln['e']['acct']
            if acc.get(a_, {}).get('type') != '자본-기타':
                continue
            if J['sec'] == '개시':
                h_ = (saq_x(s, a_) * rate_x(i, s, 'acq')).rnd() if co[s].get('foreign') else saq_x(s, a_)
                out[id(Ln)] = -(eq_was_x(i, s, a_) - h_)
            else:
                out[id(Ln)] = -(eq_now_x(i, s, a_) - eq_was_x(i, s, a_))
        return out

    RETAX = 'PPA 이연법인세 세율 변동 재측정'

    def d_retax(J, i, opening):
        x = ppa_retax_x(i, J['blk'], opening)
        return {} if x is None else {id(Ln): (x if Ln['e']['acct'] == A['DTL'] else -x) for Ln in J['lines']}

    def d_ppa(J, P, i):
        if RETAX in (J['memo'] or ''):
            return d_retax(J, i, False)
        m_ = re.search(r'PPA (.+) 공정가치 차액 실현 [\d.,]+%\((\d{4}-\d{2}-\d{2})\)$', J['memo'] or '')
        if m_:
            rr = RSCH.get((i, J['blk'], m_.group(1), D_(m_.group(2))))
            if rr is None:
                return {}
            return {id(Ln): x for Ln, x in zip(eng_order(J), (ref(PPAt, rr, 9), -ref(PPAt, rr, 9), ref(PPAt, rr, 13), -ref(PPAt, rr, 13)))}
        m_ = re.search(r'PPA (.+) 상각 [\d.]+개월$', J['memo'] or '')
        if not m_:
            return {}
        rr = SCHED.get((i, J['blk'], m_.group(1)))
        if rr is None:
            return {}
        it = next((x for x in meta['ppa'].get(J['blk'], []) if x['item'] == m_.group(1)), None)
        out = {}
        ls = eng_order(J)               # 비용, 상각누계액 순. 차액이 음수면 차변·대변이 뒤집힌다
        exp_l = next((Ln for Ln in ls if Ln['e']['acct'] == it['exp']), None)
        if exp_l is None:
            return {}
        out[id(exp_l)] = ref(PPAt, rr, 12)
        acc_l = next((Ln for Ln in ls if Ln['e']['acct'] == it['accum'] and Ln is not exp_l), None)
        if acc_l is not None:
            out[id(acc_l)] = -lsx(exp_l)
        dtl = next((Ln for Ln in J['lines'] if Ln['e']['acct'] == A['DTL']), None)
        if dtl is not None:
            out[id(dtl)] = ref(PPAt, rr, 14)
        return out

    def d_open(J, P, i):
        """개시(전기말 누적 이월): 직전 회계연도말 조정분개 중 같은 블록·종류·이월 계정 합계."""
        pi = prev_fy(i)
        if pi is None:
            return {}
        out = {}
        for Ln in J['lines']:
            e = Ln['e']
            x = aj_sumifs(pi, dict(P=f"{e['blk']}|{e['kind']}|{e['acct']}"))
            out[id(Ln)] = x
        return out

    def d_nci(J, P, i):
        s = J['blk']
        out = {}
        if '영업권 상각 중 비지배 몫' in J['memo'] and (i, s) in gsplit and (i, s) in EVB:
            rr = EVB[(i, s)][0][1]
            y = (ref(PPAt, GSCHED[(i, s)], 17) * (ref(NCIt, rr, 5) - ref(NCIt, rr, 6)) / ref(NCIt, rr, 5)).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == RE_:
                    out[id(Ln)] = -y
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = y
        elif re.search(r'자본 변동\(.+\) 중 비지배 몫', J['memo']):
            a_ = re.search(r'자본 변동\((.+)\) 중 비지배 몫', J['memo']).group(1)
            n, o_ = neff_x(s, i) or nci_x(s, i), eq_was_x(i, s, a_) if a_ in acc else None
            if n is None or o_ is None:
                return {}
            y = (n * (eq_now_x(i, s, a_) - o_)).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == a_:
                    out[id(Ln)] = -y
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = y
        elif '이익잉여금 직접 변동 중 비지배 몫' in J['memo']:
            t, n = tr_x(i, s), nci_x(s, i)
            if t is None or n is None:
                return {}
            y = (n * t).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == RE_:
                    out[id(Ln)] = y
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = -y
        elif '당기순이익 중 비지배 몫' in J['memo'] and (i, s) in NCIB:
            for Ln in J['lines']:
                if Ln['e']['acct'] == RE_:
                    out[id(Ln)] = ref(NCIt, NCIB[(i, s)], 16)
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = -ref(NCIt, NCIB[(i, s)], 16)
        elif '해외사업환산차이 중 비지배 몫' in J['memo']:
            pi = prev_fy(i)
            acq_in = D_(co[s]['acq']) >= D_(P['fy_start'])
            cur = TRC.get((i, s, CTA_))
            was_ = TRC.get((pi, s, CTA_)) if pi is not None else None
            if not cur or (not acq_in and pi is not None and not was_ and (pi, s) not in FXB):
                return {}
            dcta = ref(FXt, cur[0], 6)
            if not acq_in and pi is not None and not was_:
                pass            # 직전 기간 환산차이 0 (환산표에 줄 없음)
            elif not acq_in and pi is not None:
                dcta = dcta - ref(FXt, TRC[(pi, s, CTA_)][0], 6)
            elif not acq_in:
                co_ = cta_open_x(i, s)
                if co_ is None:
                    return {}
                dcta = dcta - co_
            sx = neff_x(s, i) or nci_x(s, i)
            if sx is None:
                return {}
            y = (sx * dcta).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = y
        return out

    def d_acq(J, P, i):
        s = J['blk']
        if s not in ACQ or not (J['sec'] == '취득시점' or (J['sec'] == '개시' and prev_fy(i) is None)):
            return {}
        a_ = ACQ[s]
        rcell = ref(PPAt, a_['rate'], 4)
        out = {}
        for Ln in J['lines']:
            e = Ln['e']
            sub = e['sub'] or ''
            if sub == '취득일 자본 제거':
                rows_ = [rr for rr, a in a_['eq_rows'] if a == e['acct']]
                if rows_:
                    sg = SIGN[acc[e['acct']]['type']]
                    out[id(Ln)] = -(xsum([ref(names['SAQ'], rr, 3) for rr in rows_]) * sg * rcell).rnd()
            elif sub.startswith('PPA ') and sub.endswith(' 공정가치 차액'):
                x = ppa_src(s, sub[len('PPA '):-len(' 공정가치 차액')], 4)
                if x is not None:
                    out[id(Ln)] = (x * rcell).rnd()
            elif sub == 'PPA 차액 이연법인세부채':
                out[id(Ln)] = (ref(PPAt, a_['rate'] + 2, 2) * rcell).rnd()
            elif sub.startswith('비지배지분 = '):
                out[id(Ln)] = -ref(PPAt, a_['nci'], 3)
            elif sub == '지배기업 투자주식 제거' or re.match(r'^\S+ 보유 투자주식 제거', sub) or sub.startswith('연결상 취득대가 = '):
                out[id(Ln)] = -ref(PPAt, a_['cons'], 3).rnd()
        return out
    def d_fx(J, P, i, recon=False):
        """영업권·공정가치 차액 마감환율 재환산: 기말 환산액 - 직전 장부(직전 환율 환산액, 당기 상각 반영).
        recon: 첫 기간 재구성(개시환율로 환산, 직전 = 취득일 환율)."""
        s = J['blk']
        c = co[s]
        if not c.get('foreign') or not (J['memo'] or '').endswith('영업권·공정가치 차액 마감환율 환산'):
            return {}
        rc = rate_x(i, s, 'ro' if recon else 'rc')
        pi = prev_fy(i)
        acq_in = D_(c['acq']) >= D_(P['fy_start'])
        if recon and s in ACQ:
            pr = ref(PPAt, ACQ[s]['rate'], 4)
        elif acq_in and s in ACQ:
            pr = ref(PPAt, ACQ[s]['rate'], 4)
        elif pi is not None and (pi, s) in RATE:
            pr = rate_x(pi, s, 'rc')
        else:
            pr = rate_x(i, s, 'ro')
        if rc is None or pr is None:
            return {}
        out = {}
        L0 = J['lines'][0]['r']
        by_sub = {}
        for Ln in J['lines']:
            by_sub.setdefault(Ln['e']['sub'] or '', []).append(Ln)
        one = lambda k_: (by_sub.get(k_) or [None])[0]
        gl = one('영업권(부분영업권) 환산차이 전액 지배')
        if gl is not None and s in ACQ and not acq_in is None:
            gw_k = ref(PPAt, ACQ[s]['nci'] + 1, 3)
            book = X(f'SUMIFS({AJ}!$E${pblk[i][0]}:$E${L0 - 1},{AJ}!$D${pblk[i][0]}:$D${L0 - 1},"{A["GW"]}",'
                     f'{AJ}!$O${pblk[i][0]}:$O${L0 - 1},"{s}")-SUMIFS({AJ}!$F${pblk[i][0]}:$F${L0 - 1},{AJ}!$D${pblk[i][0]}:$D${L0 - 1},'
                     f'"{A["GW"]}",{AJ}!$O${pblk[i][0]}:$O${L0 - 1},"{s}")',
                     sum(Ln['e']['amt'] for Ln in LINES[i] if Ln['r'] < L0 and Ln['e']['acct'] == A['GW'] and Ln['e']['blk'] == s))
            gr_ = GSCHED.get((i, s))
            if gr_ and recon:
                gfc = ref(PPAt, gr_, 3) - ref(PPAt, gr_, 9)
            else:
                gfc = (ref(PPAt, gr_, 3) - ref(PPAt, gr_, 9) - ref(PPAt, gr_, 10)) if gr_ else gw_k / ref(PPAt, ACQ[s]['rate'], 4)
            lo_ = 1 if cst_x(f'subs|{s}|led|gw_imp_fc') is not None else 0
            im_ = [cell_x('SGWI', rr, 3) for rr, row in SR('SGWI') if _s(row[0]) == s and lo_ <= (_ival(row[1]) or 0) <= (0 if recon else i + 1)]
            im_ += [cst_x(f'subs|{s}|led|gw_imp_fc')] if lo_ and not recon else []
            if im_:
                gfc = gfc - xsum(im_)
            dg = (gfc * rc).rnd() - book
            out[id(gl)] = dg
            for Ln in J['lines']:
                if Ln['e']['acct'] == CTA_ and Ln['e'].get('oci') == 'GW':
                    out[id(Ln)] = -lsx(gl)
        net = []
        dtl_now, dtl_prev, t_cur = [], [], []
        ok = True
        F0_, d1_ = D_(P['fy_start']), D_(P['date']) + _dt.timedelta(days=1)
        for k_, it in enumerate(meta['ppa'].get(s, [])):
            fv = ppa_src(s, it['item'], 4)
            # 재측정 뒤 세율(기말)과 전기까지의 세율(직전 장부, 당기 상각)
            tx = ppa_tax(s, it['item']) if recon else ppa_rate(i, s, it['item'])
            txn = ppa_rate(i, s, it['item'], opening=True) if recon else ppa_rate(i, s, it['item'], after=True)
            if fv is None or tx is None:
                ok = False
                break
            l1 = one(f'PPA {it["item"]}')
            # 처분·판매로 실현된 몫은 남은 차액에서 빠진다: 기말 남은 비율 x 마감환율 - (기초 남은 비율 x 직전 환율 - 당기 실현액)
            q0, q1 = rl_x(i, s, k_, it['item'], F0_), rl_x(i, s, k_, it['item'], F0_ if recon else d1_)
            one_ = X('1', 1)
            f1 = fv * (one_ - q1) if q1 is not None else fv
            f0 = fv * (one_ - q0) if q0 is not None and not recon else fv
            rls = [(fv * q0 * rc).rnd()] if (recon and q0 is not None) else [] if recon else [
                ref(PPAt, rr_, 9) for (i_, s_, n_, _), rr_ in RSCH.items() if (i_, s_, n_) == (i, s, it['item'])]
            if recon and q0 is not None:
                t_cur.append((fv * tx * q0 * rc).rnd())
            elif not recon:
                t_cur += [ref(PPAt, rr_, 13) for (i_, s_, n_, _), rr_ in RSCH.items() if (i_, s_, n_) == (i, s, it['item'])]
            if l1 is not None:
                out[id(l1)] = (f1 * rc).rnd() - (f0 * pr).rnd()
                if rls:
                    out[id(l1)] = out[id(l1)] + xsum(rls)
                net.append(lsx(l1))
            rr = SCHED.get((i, s, it['item']))
            if it['amort'] and rr is not None and recon:
                cum_i = ref(PPAt, rr, 4) * ref(PPAt, rr, 8) / ref(PPAt, rr, 5)
                cum_p = X('0', 0)
                l2 = one(f'PPA {it["item"]} 상각누계')
                if l2 is not None:
                    out[id(l2)] = -(cum_i * rc).rnd() + (cum_i * rc).rnd()
                    net.append(lsx(l2))
                t_cur.append((cum_i * tx * rc).rnd())
            elif it['amort'] and rr is not None:
                cum_i = ref(PPAt, rr, 4) * (ref(PPAt, rr, 8) + ref(PPAt, rr, 9)) / ref(PPAt, rr, 5)
                cum_p = ref(PPAt, rr, 4) * ref(PPAt, rr, 8) / ref(PPAt, rr, 5)
                l2 = one(f'PPA {it["item"]} 상각누계')
                if l2 is not None:
                    out[id(l2)] = -(cum_i * rc).rnd() + (cum_p * pr).rnd() + ref(PPAt, rr, 12)
                    net.append(lsx(l2))
                t_cur.append(ref(PPAt, rr, 14))
            elif it['amort']:
                ok = False
                break
            else:
                cum_i = cum_p = X('0', 0)
            dtl_now.append((f1 - cum_i) * txn)
            dtl_prev.append((f0 - cum_p) * tx)
        if ok:
            l3 = one('PPA 이연법인세부채')
            t_cur += [lsx(L) for L in LINES[i] if L['e']['blk'] == s and L['e']['kind'] == 'PPA상각' and L['e']['acct'] == A['DTL']
                      and RETAX in (L['J']['memo'] or '') and (L['e']['sec'] == '개시') == recon]
            if l3 is not None:
                out[id(l3)] = -(xsum(dtl_now) * rc).rnd() + (xsum(dtl_prev) * pr).rnd() - xsum(t_cur)
                net.append(lsx(l3))
            sx = cox(s, 6)
            for Ln in J['lines']:
                if (Ln['e']['sub'] or '').startswith('FV차액 환산차이 지배') and sx is not None and net:
                    out[id(Ln)] = -(sx * xsum(net)).rnd()
        return out
    GWJ = {}

    def d_gwa(J, P, i):
        rr = GSCHED.get((i, J['blk']))
        if rr is None or not re.search(r'영업권 상각 [\d.]+개월$', J['memo'] or ''):
            return {}
        col = 12
        if (i, J['blk']) in gsplit:
            n_ = GWJ.setdefault((i, J['blk']), [])
            if id(J) not in n_:
                n_.append(id(J))
            col = 15 if n_.index(id(J)) == 0 else 17
        out = {}
        pos = [Ln for Ln in J['lines'] if Ln['e']['acct'] != A['GW'] and Ln['e']['amt'] > 0]
        if (i, J['blk']) in gsplit and len(pos) == 2:
            # 이벤트 전·후 상각 분개가 한 분개(같은 적요)로 묶인 경우: 차변·대변 줄을 순서대로 이벤트 전, 후
            neg = [Ln for Ln in J['lines'] if Ln['e']['acct'] == A['GW'] and Ln['e']['amt'] < 0]
            for k_, c_ in enumerate((15, 17)):
                out[id(pos[k_])] = ref(PPAt, rr, c_)
                if len(neg) == 2:
                    out[id(neg[k_])] = -ref(PPAt, rr, c_)
            return out
        for Ln in J['lines']:
            if Ln['e']['acct'] != A['GW'] and Ln['e']['amt'] > 0:
                out[id(Ln)] = ref(PPAt, rr, col)
        return out
    def recon_cum(i, s, it):
        rr = SCHED.get((i, s, it['item']))
        return (ref(PPAt, rr, 4) * ref(PPAt, rr, 8) / ref(PPAt, rr, 5)) if rr is not None else None

    def rseg_of(J):
        """재구성 PPA 상각 분개의 (구간 번호, 항목, 근거 행). 같은 항목 분개는 구간 순서대로 나온다."""
        pat = lambda J2: (re.search(r'PPA (.+) 상각 [\d.]+개월$', J2['memo'] or '') or [None, None])[1] if J2['kind'] == 'PPA상각' else None
        k_ = pat(J)
        rows_ = [g for g in RSEG.get((J['i'], J['blk']), []) if g[1] == k_]
        n = nth(J, lambda J2: pat(J2) == k_) if k_ else len(rows_)
        return rows_[n] if n < len(rows_) else None

    def d_ppa_open_real(J, i, s, item, d_):
        """첫 기간 전 처분·판매 실현: 차액 x 실현 비율(누계 반올림 차이), 세효과는 실현 전·후 남은 잔액 x 세율 차이."""
        its, F0 = meta['ppa'].get(s, []), D_(Ps[i]['fy_start'])
        k = next((n for n, y in enumerate(its) if y['item'] == item), None)
        rr = next((q_ for dd_, q_ in PREAL.get((s, item), []) if dd_ == d_), None)
        rx = ro_x(i, s) if co[s].get('foreign') else X('1', 1)
        if k is None or rr is None or rx is None:
            return {}
        z, q, q0 = X('0', 0), real_q(rr), rl_x(i, s, k, item, d_)
        q0 = q0 if q0 is not None else z
        fv, tx = ppa_src(s, item, 4), ppa_tax(s, item)
        if fv is None or tx is None:
            return {}
        if co[s].get('foreign'):
            x, t = (fv * q * rx).rnd(), (fv * tx * q * rx).rnd()
        else:
            x = (fv * (q0 + q)).rnd() - (fv * q0).rnd()

            def rest(own):
                parts = []
                for n, y in enumerate(its):
                    f_, t_ = ppa_src(s, y['item'], 4), ppa_tax(s, y['item'])
                    cum = recon_cum(i, s, y) if y['amort'] and y['life'] else z
                    qn = own if n == k else (rl_x(i, s, n, y['item'], F0) if n < k else None)
                    if f_ is None or t_ is None or cum is None:
                        return None
                    parts.append(((f_ * (X('1', 1) - qn) if qn is not None else f_) - cum) * t_)
                return xsum(parts).rnd()
            a0, a1 = rest(q0), rest(q0 + q)
            if a0 is None or a1 is None:
                return {}
            t = a0 - a1
        return {id(Ln): y for Ln, y in zip(eng_order(J), (x, -x, t, -t))}

    def d_ppa_open(J, P, i):
        """재구성 PPA 상각(취득일부터 기초 전일까지): 상각액 = 차액 x 기초 누적 개월 / 내용연수 x 개시환율."""
        s = J['blk']
        if RETAX in (J['memo'] or ''):
            return d_retax(J, i, True)
        m_ = re.search(r'PPA (.+) 공정가치 차액 실현 [\d.,]+%\((\d{4}-\d{2}-\d{2})\)$', J['memo'] or '')
        if m_:
            return d_ppa_open_real(J, i, s, m_.group(1), D_(m_.group(2)))
        m_ = re.search(r'PPA (.+) 상각 [\d.]+개월$', J['memo'] or '')
        if not m_:
            return {}
        if (i, s) in RSEG:
            g = rseg_of(J)
            if g is None:
                return {}
            x, t = ref(PPAt, g[2], 10), ref(PPAt, g[2], 14)
            return {id(Ln): y for Ln, y in zip(eng_order(J), (x, -x, t, -t))}
        its = [x for x in meta['ppa'].get(s, []) if x['amort'] and x['life']]
        k = next((n for n, x in enumerate(its) if x['item'] == m_.group(1)), None)
        if k is None:
            return {}
        it = its[k]
        cum = recon_cum(i, s, it)
        rx = ro_x(i, s)
        if cum is None or rx is None:
            return {}
        x = (cum * rx).rnd()
        if co[s].get('foreign'):
            tx_ = ppa_tax(s, it['item'])
            t = (cum * tx_ * rx).rnd() if tx_ is not None else None
        else:
            def tgt(upto):
                parts = []
                for n, y in enumerate(its):
                    tr_ = ppa_tax(s, y['item'])
                    fv = ppa_src(s, y['item'], 4)
                    cy = recon_cum(i, s, y) if n <= upto else X('0', 0)
                    if tr_ is None or fv is None or cy is None:
                        return None
                    parts.append((fv - cy) * tr_)
                return xsum(parts).rnd()
            a0, a1 = tgt(k - 1), tgt(k)
            t = (a0 - a1) if (a0 is not None and a1 is not None) else None
        out = {}
        for Ln in J['lines']:
            e = Ln['e']
            if e['acct'] == it['accum'] and e['amt'] < 0:
                out[id(Ln)] = -x
            elif e['acct'] == RE_ and e['amt'] > 0:
                out[id(Ln)] = x
            elif e['acct'] == A['DTL'] and t is not None:
                out[id(Ln)] = t
            elif e['acct'] == RE_ and e['amt'] < 0 and t is not None:
                out[id(Ln)] = -t
        return out

    def d_gwa_open(J, P, i):
        """재구성 영업권 상각: 기초 누적 상각(기능통화, 영업권 상각 스케줄) x 개시환율."""
        s = J['blk']
        rr = GSCHED.get((i, s))
        rx = ro_x(i, s)
        if rx is None or not re.search(r'영업권 상각 [\d.]+개월$', J['memo'] or ''):
            return {}
        if rr is not None:
            x = (ref(PPAt, rr, 9) * rx).rnd()
        else:
            g = Ps[i]['info'][s].get('gw') or {}
            if s not in ACQ or cox(s, 20) is None or cox(s, 8) is None:
                return {}
            life = cox(s, 20) * 12
            acq_f = cox(s, 8).f
            sm = g.get('sm') or 1
            ast = f'DATE(YEAR({acq_f})-IF(MONTH({acq_f})<{sm},1,0),{sm},1)' if g.get('basis') == '연할' else acq_f
            F1 = D_(Ps[i]['fy_start']) - _dt.timedelta(days=1)
            a_ = ACQ[s]
            gfc = ref(PPAt, a_['nci'] + 1, 3) / ref(PPAt, a_['rate'], 4)
            cm = X(f'MIN({life.f},{_am_x(ast, _date_f(F1), half_x.f)})', g.get('cum_m', 0))
            x = (gfc * cm / life * rx).rnd()
            x = X(x.f, float('nan')) if not g else X(x.f, r0(gfc.v * g.get('cum_m', 0) / life.v * rx.v))
        out = {}
        for Ln in J['lines']:
            if Ln['e']['acct'] == A['GW'] and Ln['e']['amt'] < 0:
                out[id(Ln)] = -x
            elif Ln['e']['acct'] == RE_ and Ln['e']['amt'] > 0:
                out[id(Ln)] = x
        return out

    def tr_x(i, s):
        """종속기업 이익잉여금 직접 변동(대변 +) = 기말 이익잉여금 - 기초(직전 기간 마감후 또는 기초 취득일 자본) + 당기 배당."""
        if not (Ps[i].get('info', {}).get(s) or {}).get('dre'):
            return None
        pi = prev_fy(i)
        # 자본 내부 대체(결손보전 등)로 이익잉여금과 주고받은 금액은 직접 변동이 아니다(consol_entries.re_direct)
        rc = [ref(AJt, Ln['r'], 5) if Ln['e']['amt'] > 0 else -ref(AJt, Ln['r'], 6) for Ln in LINES[i] if Ln['e']['blk'] == s and Ln['e']['sec'] == '당기' and Ln['e']['acct'] == RE_
              and (Ln['e']['kind'] == '자본대체' or str(Ln['e'].get('sub') or '').startswith('자본 내부 대체'))]
        if co[s].get('foreign'):
            # 해외: 환산 working 이익잉여금 줄의 기말·기초 역사적 금액, 배당 표시통화
            fr = [q_ for a_, q_ in ((FXB.get((i, s)) or {}).get('rows') or {}).items() if acc[a_]['type'] == '자본-이익잉여금']
            if not fr:
                return None
            dv = [x_ for x_ in (ref(FXt, q_, 9) for q_ in fr) if x_.v == x_.v]
            return xsum([ref(FXt, q_, 8) - ref(FXt, q_, 6) for q_ in fr] + dv + [-x_ for x_ in rc])
        res = [a_ for a_ in meta['acc_order'] if acc[a_]['type'] == '자본-이익잉여금']
        z = X('0', 0)
        cur = xsum([-(bal_x(s, a_, i) or z) for a_ in res])
        if pi is not None and s in Ps[pi]['tr']:
            pls = [a_ for a_ in meta['acc_order'] if acc[a_]['type'] in ('수익', '비용') and (s, a_, pi) in BAL]
            opn = xsum([-(bal_x(s, a_, pi) or z) for a_ in res]) - xsum([bal_x(s, a_, pi) for a_ in pls] or [z])
        elif D_(co[s]['acq']) >= D_(Ps[i]['fy_start']):
            opn = xsum([-saq_x(s, a_) for a_ in res])
        elif has_state(i, s):
            opn = xsum([-(cst_x(f'subs|{s}|eq_hist|{a_}') or z) for a_ in res])
        else:
            return None
        rows_ = [rr for rr, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[1]) == s and common_div(row)]
        dv = xsum([ref(names['SDV'], rr, 4) for rr in rows_]) if rows_ else z
        return xsum([cur - opn + dv] + [-x_ for x_ in rc])

    def tr_tgt(i, s):
        """이익잉여금 직접 변동을 받는 비재분류 기타포괄손익 공시계정(감소가 가장 큰 계정), 없으면 None."""
        pi = prev_fy(i)
        fc = Ps[i]['tr'].get(s, {}).get('fc', {})
        fp = Ps[pi]['tr'].get(s, {}).get('fc', {}) if pi is not None else {}
        cand = [a_ for a_ in fc if acc[a_]['type'] == '자본-OCI누계' and a_ != CTA_
                and meta['disc_cls'].get(acc[a_]['disc'], {}).get('recycle_set') is False]
        if not cand:
            return None
        return acc[max(cand, key=lambda a_: fc.get(a_, 0) - fp.get(a_, 0))]['disc']

    def own_tr_x(i, s):
        """지배 몫 대체액 = 직접 변동 - 비지배 몫 ROUND(비지배율 x 직접 변동)."""
        t = tr_x(i, s)
        if t is None:
            return None
        n = nci_x(s, i)
        return t - (n * t).rnd() if n is not None and abs(n.v) > 1e-12 else t

    def d_nci_open(J, P, i):
        """재구성 비지배 몫: 자본 누적 변동(역사적 원화 - 취득일 원화) x 비지배율, 환산차이 x 비지배율, PPA 세후 상각 x 비지배율."""
        s = J['blk']
        memo = J['memo'] or ''
        n = nci_x(s, i)
        if n is None:
            return {}
        out = {}
        fb = FXB.get((i, s))
        m_ = re.search(r'\((\d{4}-\d{2}-\d{2})부터(?:, 비율 [\d.]+)?\)$', memo)
        if m_ and co[s].get('foreign'):
            # 해외 첫 기간 전 지분변동 구간: 구간 비지배율 x (구간 원화 증가 또는 원화 누적 변동 x 구간 비율, 구간 환산차이 증가)
            fs_ = fx_seg(i, s)
            if fs_ is None:
                return {}
            sg = fs_['sg']
            j = next((k for k, g in enumerate(sg) if g['st'][0] == D_(m_.group(1))), None)
            if j is None:
                return {}
            n = X('1', 1) - sg[j]['p']
            ma = re.search(r'자본 변동\((.+)\) 중 비지배 몫', memo)
            if ma:
                a_ = ma.group(1)
                sk = fs_['out'][j]['seg'].get(a_)
                base = sk if sk is not None else (sg[j]['w1'] - sg[j]['w0']) * fs_['chg_k'].get(a_, X('0', 0))
                x = -(n * base).rnd()
                return {id(Ln): (-x if Ln['e']['acct'] == NCI_ else x) for Ln in J['lines']}
            if '해외사업환산차이 중 비지배 몫' in memo:
                cur = fs_['out'][j]['cta']
                if cur is None:
                    return {}
                prev = fs_['out'][j - 1]['cta'] if j > 0 else X('0', 0)
                y = (n * (cur - prev)).rnd()
                return {id(Ln): (-y if Ln['e']['acct'] == CTA_ else y) for Ln in J['lines']}
            return {}
        if m_:
            # 첫 기간 전 지분변동 구간: 그 구간 비지배율 x (구간 손익 비율 x 누적 변동, 또는 구간 상각 세후)
            sg = segs(i, s)
            j = next((k for k, g in enumerate(sg) if g['st'][0] == D_(m_.group(1))), None)
            if j is None:
                return {}
            n = X('1', 1) - sg[j]['p']
            ma = re.search(r'자본 변동\((.+)\) 중 비지배 몫', memo)
            if ma:
                a_ = ma.group(1)
                x = -(n * (sg[j]['w1'] - sg[j]['w0']) * (eq_open_x(i, s, a_) - saq_x(s, a_))).rnd()
            else:
                ls = [L for L in LINES[i] if L['e']['blk'] == s and L['e']['sec'] == '개시' and L['e']['kind'] == 'PPA상각' and L['e']['acct'] == RE_
                      and ((rseg_of(L['J']) or [None])[0] == j or (j == len(sg) - 1 and RETAX in (L['J']['memo'] or '')))]
                x = (n * -xsum([lsx(L) for L in ls])).rnd()
            return {id(Ln): (-x if Ln['e']['acct'] == NCI_ else x) for Ln in J['lines']}
        m_ = re.search(r'자본 변동\((.+)\) 중 비지배 몫$', memo)
        if m_:
            a = m_.group(1)
            if co[s].get('foreign'):
                if fb is None or a not in fb['rows']:
                    return {}
                dl = ref(FXt, fb['rows'][a], 8) - (saq_x(s, a) * rate_x(i, s, 'acq')).rnd()
            else:
                dl = (eq_open_x(i, s, a) - saq_x(s, a)).rnd()
            y = (n * dl).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == a:
                    out[id(Ln)] = -y
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = y
        elif memo.endswith('해외사업환산차이 중 비지배 몫'):
            cta = cta_open_x(i, s)
            if cta is None:
                return {}
            y = (n * cta).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == CTA_:
                    out[id(Ln)] = -y
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = y
        elif '당기순이익 중 비지배 몫' in memo:
            pj = [Ln for Ln in JL if Ln['i'] == i and Ln['e']['blk'] == s and Ln['e']['sec'] == '개시' and Ln['e']['kind'] == 'PPA상각'
                  and Ln['e']['acct'] == RE_]
            if not pj:
                return {}
            adj = -xsum([lsx(Ln) for Ln in pj])
            x = (n * adj).rnd()
            for Ln in J['lines']:
                if Ln['e']['acct'] == RE_:
                    out[id(Ln)] = x
                elif Ln['e']['acct'] == NCI_:
                    out[id(Ln)] = -x
        return out

    def d_upe(J, P, i, recon=False):
        """내부거래 유형자산 미실현이익: 처분이익 제거, 감가상각 실현, 이연법인세(매입회사 세율)."""
        memo = J['memo'] or ''
        m_ = re.match(r'^(?:개시\(재구성\): )?(\S+) (?:(\S+)에서 (\S+)로|판매 (\S+) 매입 (\S+)) ', memo)
        if not m_:
            return {}
        u = upe_x(m_.group(1), i)
        if u is None:
            return {}
        _, row = UPR[m_.group(1)]
        asset, accum, dep, gain = _s(row[7]), _s(row[8]), _s(row[9]), _s(row[10])
        a1_ = (_s(row[20]) if len(row) > 20 and _s(row[20]) else asset) if u.get('trd') else asset
        out = {}
        if u.get('trd') and '미실현 차액 대체(' in memo:
            rr_ = UPR[m_.group(1)][0]
            amt = u['G'] + (u['c_k'] if 'c_k' in u and len(row) > 17 and hasattr(row[17], 'year') and _dd(row[17]) < u['trd'] else X('0', 0))
            for Ln in J['lines']:
                if Ln['e']['acct'] == asset and Ln['e']['amt'] > 0:
                    out[id(Ln)] = amt
                elif Ln['e']['acct'] == a1_ and Ln['e']['amt'] < 0:
                    out[id(Ln)] = -amt
            return out
        if u.get('trd') and u['trd'] < D_(P['fy_start']):
            asset = a1_          # 대체가 기초 전: 기초 재구성 줄은 대체 후 계정
        give_ = None
        if '연결 추가 조정 기초 재구성' in memo and not memo.endswith('비지배 배분') and 'd_o' in u:
            uo_x = u['d_o'] + u['c_o'] - u['xc_o']
            tx = (u['u_o'] * u['t']).rnd() - (u['u_ob'] * u['t']).rnd()
            give_ = [(RE_, uo_x - tx), (A['DTA'], tx), (asset, -u['c_o']), (accum, u['xc_o'] - u['d_o'])]
        elif '자본화 부대비용 연결 비용 처리' in memo and 'c_k' in u:
            give_ = [(_s(row[16]), u['c_k']), (asset, -u['c_k'])]
        elif '자본화 부대비용 상각 취소' in memo and 'xc_k' in u:
            give_ = [(accum, u['xc_k'] - u['xc_o']), (dep, -(u['xc_k'] - u['xc_o']))]
        elif '추가 상각' in memo and '연결 잔여 내용연수' in memo and 'd_k' in u:
            give_ = [(dep, u['d_k'] - u['d_o']), (accum, -(u['d_k'] - u['d_o']))]
        if give_ is not None:
            for Ln in J['lines']:
                hit = next((g_ for g_ in give_ if g_[0] == Ln['e']['acct'] and abs(g_[1].v - Ln['e']['amt']) <= 0.5), None)
                if hit:
                    out[id(Ln)] = hit[1]
            return out
        if recon and '기초 누적(재구성)' in memo and not memo.endswith('비지배 배분'):
            tx = (u['u_o'] * u['t']).rnd()
            for Ln in J['lines']:
                a, v = Ln['e']['acct'], Ln['e']['amt']
                if a == RE_:
                    out[id(Ln)] = u['u_o'] - tx
                elif a == A['DTA']:
                    out[id(Ln)] = tx
                elif a == asset and v < 0:
                    out[id(Ln)] = -u['G']
                elif a in (accum, asset) and v > 0:
                    out[id(Ln)] = u['x_o']
        elif '처분이익 제거' in memo:
            for Ln in J['lines']:
                a, v = Ln['e']['acct'], Ln['e']['amt']
                if a == gain and v > 0:
                    out[id(Ln)] = u['G']
                elif a == asset and v < 0:
                    out[id(Ln)] = -u['G']
        elif '감가상각 실현' in memo:
            x = u['x_m'] - u['x_o']
            for Ln in J['lines']:
                a, v = Ln['e']['acct'], Ln['e']['amt']
                if a == accum and v > 0:
                    out[id(Ln)] = x
                elif a == dep and v < 0:
                    out[id(Ln)] = -x
        elif '상각 자산 외부 처분(' in memo:
            dep_ = '비상각 자산' not in memo
            x = u['G'] if dep_ else u['x_k'] - u['x_o']
            give_ = [(asset, x), (accum, -u['x_m']), (gain, -(u['G'] - u['x_m']))] if dep_ else [(asset, x), (gain, -x)]
            for Ln in J['lines']:
                hit = next((g_ for g_ in give_ if g_[0] == Ln['e']['acct'] and g_[1].v == Ln['e']['amt']), None)
                if hit:
                    out[id(Ln)] = hit[1]
        elif memo.endswith('미실현이익 이연법인세'):
            d = (u['u_k'] * u['t']).rnd() - (u['u_o'] * u['t']).rnd()
            for Ln in J['lines']:
                a = Ln['e']['acct']
                if a == A['DTA']:
                    out[id(Ln)] = d
                elif a == A['TAX']:
                    out[id(Ln)] = -d
        return out

    def d_eqm(J, P, i):
        """관계기업 지분법(원가 장부): 지분법손익·수취 배당 = 지분법 작업 셀, 투자주식 변동은 대차 차액."""
        s = J['blk']
        rr = ASCB.get((i, s))
        if rr is None or J['sec'] != '당기':
            return {}
        out = {}
        for Ln in J['lines']:
            sub = Ln['e']['sub'] or ''
            if sub == '지분법손익(비현금 손익조정)':
                out[id(Ln)] = -ref(PPAt, rr, 12)
            elif sub == '보유회사 배당금수익 취소(투자주식 회수)':
                out[id(Ln)] = ref(PPAt, rr, 13)
        return out

    EQW = {(_s(row[0]), _ival(row[1])): (rr, row) for rr, row in SR('SEQM') if _s(row[0])}

    def eqw_x(s, i, col, depth=0):
        """지분법 시트 칸(1부터). 기초 칸이 공란이면 직전 기간 기말(기초 누적 지분법손익은 직전 기초 + 직전 당기)."""
        if (s, i + 1) not in EQW or depth > 6:
            return None
        rr, row = EQW[(s, i + 1)]
        v = row[col - 1] if len(row) >= col else None
        if v not in (None, ''):
            return ref(names['SEQM'], rr, col)
        pi = prev_fy(i)
        if col in (5, 7, 9) and pi is not None:
            if col == 5:
                a0, a1 = eqw_x(s, pi, 5, depth + 1), eqw_x(s, pi, 6, depth + 1)
                return (a0 + a1) if (a0 is not None and a1 is not None) else None
            return eqw_x(s, pi, col + 1, depth + 1)
        if col == 4:
            return cox(s, 9)
        if col == 3:
            return bal_x(meta['parent'], co[s]['inv_acct'], i)
        if col in (5, 7, 9) and D_(co[s]['acq']) >= D_(Ps[i]['fy_start']):
            return X('0', 0)
        return None

    def d_eqw(J, P, i):
        """지분법 장부 종속기업 원가 환원: 지분법 시트 칸 참조, 투자주식 줄은 대차 차액."""
        s = J['blk']
        g = {c_: eqw_x(s, i, c_) for c_ in (3, 4, 5, 6, 7, 8, 9, 10)}
        if any(v is None for v in g.values()) or co[s].get('disp') and D_(P['fy_start']) <= D_(co[s]['disp']) <= D_(P['date']):
            return {}
        dvs = [rr for rr, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[1]) == s]
        div = xsum([ref(names['SDV'], rr, 5) for rr in dvs])
        cdo = g[4] + g[5] + g[6] + g[8] + g[10] - g[3] - div
        out = {}
        for Ln in J['lines']:
            sub = Ln['e']['sub'] or ''
            if sub == '기초 누적 지분법손익 제거':
                out[id(Ln)] = g[5].rnd()
            elif sub.startswith('기초 누적 수취배당금'):
                out[id(Ln)] = -cdo.rnd()
            elif sub == '지분법자본변동 기초 누계 제거':
                out[id(Ln)] = g[7].rnd()
            elif sub == '지분법이익잉여금변동 기초 누계 제거':
                out[id(Ln)] = g[9].rnd()
            elif sub.startswith('당기 지분법손익 제거'):
                out[id(Ln)] = g[6].rnd()
            elif sub == '당기 수취배당금 원가법 배당수익 인식':
                out[id(Ln)] = -div.rnd()
            elif sub == '지분법자본변동 당기 변동 제거':
                out[id(Ln)] = g[8].rnd() - g[7].rnd()
            elif sub == '지분법이익잉여금변동 당기 변동 제거':
                out[id(Ln)] = g[10].rnd() - g[9].rnd()
        return out

    def d_ob(J, P, i):
        """투자 일시적차이 이연법인세: 기타포괄손익 세효과 = 근거 셀, 나머지(목표 - 기초 + 세효과)는 법인세비용."""
        s = J['blk']
        rr = OBB.get((i, s))
        if rr is not None and J['sec'] == '당기' and '이연법인세 표시: ' in (J['memo'] or ''):
            # 표시 계정 재분류: 지배기업 순액이 자산이면 잔액 전부, 부채면 0 이 되도록 이연법인세자산 계정을 맞춘다
            cur = xsum([lsx(L) for L in LINES[i] if L['e']['blk'] == s and L['e']['kind'] == J['kind'] and L['e']['acct'] == A['DTA']
                        and L['J'] is not J] or [X('0', 0)])
            x = (ref(DTt, rr, 23) if J['memo'].endswith('자산') else X('0', 0)) - cur
            return {id(Ln): (x if Ln['e']['acct'] == A['DTA'] else -x) for Ln in J['lines']}
        if rr is None or J['sec'] != '당기' or '(장부금액' not in (J['memo'] or ''):
            return {}
        c0 = 13
        tgt, op, rt = ref(DTt, rr, c0 + 10), ref(DTt, rr, c0 + 11), ref(DTt, rr, c0 + 9)
        n = neff_x(s, i) or nci_x(s, i)
        out, qs, prev = {}, [], None
        for Ln in eng_order(J):
            sub, a_ = Ln['e']['sub'] or '', Ln['e']['acct']
            if sub == '기타포괄손익 변동분 세효과':
                if a_ == CTA_:
                    q = ref(DTt, rr, c0 + 13)
                else:
                    o_ = eq_was_x(i, s, a_)
                    if o_ is None or n is None:
                        return {}
                    dl = eq_now_x(i, s, a_) - o_
                    q = (rt * -(dl - (n * dl).rnd())).rnd()
                out[id(Ln)] = q
                qs.append(Ln)
                prev = Ln
            elif sub.startswith('기타포괄손익 인식분 세율 변동') and a_ != A['DTL']:
                # 전에 기타포괄손익으로 인식한 세효과 x (새 세율 / 종전 세율 - 1)
                r_0 = cst_x(f'subs|{s}|ob_rt') if prev_fy(i) is None else None
                r_0 = r_0 or tax_row(s, i, 4) or (cox(s, 17) if filled('SCO', CO_ROW[s], 17) else co_tax(meta['parent']))
                q0 = aj_lines([L for L in LINES[i] if L['e']['blk'] == s and L['e']['kind'] == J['kind'] and L['e']['sec'] == '개시' and L['e']['acct'] == a_])
                out[id(Ln)] = (q0 * rt / r_0).rnd() - q0
                qs.append(Ln)
                prev = Ln
            elif prev is not None and a_ == A['DTL']:
                out[id(Ln)] = -lsx(prev)
                prev = None
            elif a_ in (A['DTL'], A['TAX']):
                x = xsum([tgt - op] + [lsx(L) for L in qs])
                out[id(Ln)] = x if a_ == A['DTL'] else -x
        return out

    def d_ev(J, P, i):
        """지분변동(추가취득·일부처분): 지분변동 근거 행 참조."""
        s = J['blk']
        m_ = re.search(r'\((\d{4}-\d{2}-\d{2})\)', J['memo'] or '')
        if not m_ or (i, s) not in EVB:
            return {}
        rr = next((r_ for d_, r_ in EVB[(i, s)] if d_.isoformat() == m_.group(1)), None)
        if rr is None:
            return {}
        cv = lambda j: ref(NCIt, rr, j)
        out = {}
        pi = prev_fy(i)
        z = X('0', 0)
        acq_in = D_(co[s]['acq']) >= D_(P['fy_start'])

        def oci_re(a_):
            """기타포괄손익누계 지배 몫 재귀속 = ROUND((지분율 후 - 전) x (기초 + 손익 비율 x (기말 - 기초))), 100% 사후 누계."""
            if a_ == CTA_ and any(e_['blk'] == s and e_.get('oci') == 'FVD' for e_ in P['entries']):
                return None
            en, o_ = eq_now_x(i, s, a_), eq_was_x(i, s, a_)
            if o_ is None:
                return None
            if a_ != CTA_:
                h_ = (saq_x(s, a_) * rate_x(i, s, 'acq')).rnd() if co[s].get('foreign') else saq_x(s, a_)
                en, o_ = en - h_, (z if acq_in else o_ - h_)
            return ((cv(6) - cv(5)) * (o_ + cv(11) * (en - o_))).rnd()
        ors = [Ln for Ln in J['lines'] if (Ln['e']['sub'] or '').startswith('기타포괄손익누계 지배 몫 재귀속')]
        ovs = {id(Ln): oci_re(Ln['e']['acct']) for Ln in ors}
        rtot = None if any(v_ is None for v_ in ovs.values()) else (xsum(list(ovs.values())) if ovs else z)
        for Ln in J['lines']:
            sub = Ln['e']['sub'] or ''
            if id(Ln) in ovs:
                if ovs[id(Ln)] is not None:
                    out[id(Ln)] = ovs[id(Ln)]
            elif sub == '기타포괄손익누계 재귀속' and rtot is not None:
                out[id(Ln)] = -rtot
            elif sub == '종속기업 자본 변동 제거':
                o_ = eq_was_x(i, s, Ln['e']['acct'])
                if o_ is not None:
                    out[id(Ln)] = -(eq_now_x(i, s, Ln['e']['acct']) - o_)
            elif sub.startswith('자본 내부 대체(결손보전 등)'):
                out[id(Ln)] = xsum([-lsx(L) for L in J['lines'] if (L['e']['sub'] or '') == '종속기업 자본 변동 제거']
                                   + [x_ for x_ in (ref(NCIt, r_, 19) for _, r_ in EVB[(i, s)]) if x_.v == x_.v])
            elif '증자 신주발행비 중 지배기업 납입분' in sub:
                q_ = next((r2 for r2, _ in ev_rows(s, D_(m_.group(1)), D_(m_.group(1)), ('ISSUE',))), None)
                ic_ = cell_x('SEV', q_, ICOST_COL + 1) if q_ else z
                ic_ = X(f'ABS({ic_.f})', abs(ic_.v))
                out[id(Ln)] = (ic_ * -cv(15) / (cv(19) + ic_)).rnd() if sub.startswith('지분율 변동') else (-cv(15) - cv(6) * cv(19)).rnd()
            elif sub.startswith('신주발행비') and '비지배 귀속' in sub:
                c_ = next((L for L in J['lines'] if '증자 신주발행비 중 지배기업 납입분' in (L['e']['sub'] or '')), None)
                if c_ is not None:
                    y = ((X('1', 1) - cv(5)) * lsx(c_)).rnd()
                    out[id(Ln)] = y if (Ln['e']['acct'] == NCI_ and '대체' not in sub) else -y
            elif sub.startswith('비지배지분 조정 =') and ors:
                if rtot is not None:
                    out[id(Ln)] = -cv(14) + rtot
            elif sub == '지배기업 장부 투자주식 변동 제거':
                out[id(Ln)] = -cv(16)
            elif sub.startswith('지배기업 장부 처분손익 제거'):
                out[id(Ln)] = cv(17)
            elif sub.startswith('비지배지분 조정 ='):
                out[id(Ln)] = -cv(14)
            elif sub.startswith('처분 지분 몫 영업권 비지배지분 대체'):
                out[id(Ln)] = -cv(18)
            elif sub.startswith('영업권 처분비율') and (i, s) in gsplit and not co[s].get('foreign'):
                # 제거액 = 이벤트일 장부금액(기초 + 취득 - 이벤트 전 상각) - (ROUND(제거 후 영업권) - ROUND(제거 후 누적 상각))
                g_ = GSCHED[(i, s)]
                pv = lambda c_: ref(PPAt, g_, c_)
                book = aj_cells(i, dict(O=s, D=A['GW'], S='개시')) + aj_cells(i, dict(O=s, D=A['GW'], S='취득시점')) - pv(15)
                kq = ref(names['SEV'], gsplit[(i, s)][0], 5) / ref(names['SEV'], gsplit[(i, s)][0], 4)
                out[id(Ln)] = -(book - (pv(3).rnd() - (pv(9) + kq * pv(14)).rnd()))
        cap_lines(J, i, out)
        return out
    is_cap = lambda L: L['e']['kind'] == '지분변동' and (L['e']['sub'] or '').startswith(('자본거래 차액(', '연결자본잉여금 부족분'))

    def cap_lines(J, i, out):
        """자본거래 차액 = 같은 이벤트(적요) 다른 줄 합계의 반대. 한 해에 이벤트가 여럿이면 차액 줄이 따로 떨어진 분개로 나온다.
        계정이 둘이면(연결자본잉여금 잔액까지 차감, 부족분 연결자본조정) 첫 계정 줄은 그 계정의 직전 잔액 전부."""
        mine = [L for L in J['lines'] if is_cap(L)]
        if not mine:
            return
        grp = sorted([L for L in LINES[i] if L['e']['blk'] == J['blk'] and L['e']['sec'] == J['sec'] and L['J']['memo'] == J['memo']
                      and L['e']['kind'] == '지분변동'], key=lambda L: eo[id(L['e'])])
        caps_, rest_ = [L for L in grp if is_cap(L)], [L for L in grp if not is_cap(L)]
        for L in mine:
            if len(caps_) == 1:
                if rest_ and L['J'] is not rest_[0]['J']:
                    out[id(L)] = -xsum([lsx(q_) for q_ in rest_])
            elif L is caps_[0]:
                prior = [q_ for q_ in LINES[i] if q_['e']['kind'] == '지분변동' and q_['e']['acct'] == L['e']['acct']
                         and (q_['e']['sec'] == '개시' and J['sec'] != '개시' or q_['e']['sec'] == J['sec'] and eo[id(q_['e'])] < eo[id(L['e'])])]
                if prior:
                    out[id(L)] = -xsum([lsx(q_) for q_ in prior])
            elif rest_ and L['J'] is not rest_[0]['J']:
                out[id(L)] = -xsum([lsx(q_) for q_ in rest_]) - lsx(caps_[0])

    def d_ev_open(J, P, i):
        """재구성 지분변동(첫 기간 전, 국내): 이벤트일 순자산 = 취득일 자본 + 손익 비율 x 누적 변동 + 자본 변동 + 공정가치 차액 순액."""
        s, out = J['blk'], {}
        m_ = re.search(r'\((\d{4}-\d{2}-\d{2})\)', J['memo'] or '')
        if m_ and co[s].get('foreign'):
            return d_ev_open_fx(J, P, i, m_)
        sg = segs(i, s) if m_ and not co[s].get('foreign') else []
        cand = [k for k, g in enumerate(sg) if g['ev'] and _dd(g['ev'][1][1]) == D_(m_.group(1))]
        if not cand:
            return {}
        j = cand[min(nth(J, lambda J2: J2['kind'] == '지분변동' and m_.group(0) in (J2['memo'] or '')), len(cand) - 1)]
        sv, z = names['SEV'], X('0', 0)
        chg = lambda a_: eq_open_x(i, s, a_) - saq_x(s, a_)
        kx = lambda g: ev_k(*g['ev'])
        cash_x = lambda g: cell_x('SEV', g['ev'][0], 6) if CASH_SIGN[ev_type(g['ev'][1])] > 0 else -cell_x('SEV', g['ev'][0], 6)
        dinv = []
        for g in sg[:j + 1]:
            rr, typ = g['ev'][0], ev_type(g['ev'][1])
            if filled('SEV', rr, 11):
                dv = ref(sv, rr, 11)
            elif typ == 'SELL' and filled('SEV', rr, 33):
                dv = (ref(sv, rr, 33) - cash_x(g)).rnd()
            elif typ == 'SELL':
                p0, p1 = ref(sv, rr, 4), ref(sv, rr, 5)
                dv = -(xsum([cox(s, 9)] + dinv) * (p0 - p1) / p0).rnd()
            else:
                dv = -cash_x(g)
            dinv.append(dv)
        rr = sg[j]['ev'][0]
        p0, p1 = ref(sv, rr, 4), ref(sv, rr, 5)
        aq = list(dict.fromkeys(q_ for _, q_ in AQ_ROWS.get(s, [])))
        rv = [a_ for a_ in eq_accts if acc[a_]['type'] in ('자본-이익잉여금', '자본-OCI누계') and ((s, a_, i) in BAL or a_ == RE_ or a_ in aq)]
        its = meta['ppa'].get(s, [])
        pac = {x_['acct'] for x_ in its} | {x_['accum'] for x_ in its if x_['accum']} | ({A['DTL']} if its else set())
        fl = [L for L in LINES[i] if L['e']['blk'] == s and L['e']['sec'] == '개시' and L['e']['acct'] in pac
              and (L['e']['kind'] == '투자자본상계' or (L['e']['kind'] == 'PPA상각' and (rseg_of(L['J']) or [99])[0] <= j))]
        nae = -xsum([saq_x(s, a_) for a_ in aq] or [z]) + sg[j]['w1'] * -xsum([chg(a_) for a_ in rv]) \
            + xsum([kx(g) for g in sg[:j]] + [lsx(L) for L in fl] or [z])
        for Ln in J['lines']:
            sub, a_ = Ln['e']['sub'] or '', Ln['e']['acct']
            if sub == '종속기업 자본 변동 제거':
                out[id(Ln)] = -chg(a_)
            elif sub == '지배기업 장부 투자주식 변동 제거':
                out[id(Ln)] = -dinv[j].rnd()
            elif sub.startswith('지배기업 장부 처분손익 제거'):
                out[id(Ln)] = (cash_x(sg[j]) + dinv[j]).rnd()
            elif sub.startswith('비지배지분 조정 ='):
                kk = kx(sg[j])
                out[id(Ln)] = -((X('1', 1) - p1) * (nae + kk) - (X('1', 1) - p0) * nae).rnd()
            elif sub == '기타포괄손익누계 지배 몫 재귀속':
                out[id(Ln)] = ((p1 - p0) * sg[j]['w1'] * chg(a_)).rnd()
        cap_lines(J, i, out)
        return out

    def d_ev_open_fx(J, P, i, m_):
        """재구성 지분변동(첫 기간 전, 해외): 이벤트일 순자산(기능통화) x 이벤트일 환율, 자본 변동 원화 = 순자산 변동액 x 이벤트일 환율,
        환산차이 누계 재귀속 = (지분율 후 - 전) x 이벤트일 환산차이 누계."""
        s, out = J['blk'], {}
        fs_ = fx_seg(i, s)
        if fs_ is None:
            return {}
        sg = fs_['sg']
        cand = [k for k, g in enumerate(sg) if g['ev'] and _dd(g['ev'][1][1]) == D_(m_.group(1))]
        if not cand:
            return {}
        j = cand[min(nth(J, lambda J2: J2['kind'] == '지분변동' and m_.group(0) in (J2['memo'] or '')), len(cand) - 1)]
        sv = names['SEV']
        cash_x = lambda g: cell_x('SEV', g['ev'][0], 6) if CASH_SIGN[ev_type(g['ev'][1])] > 0 else -cell_x('SEV', g['ev'][0], 6)
        fb = FXB.get((i, s))
        dinv = []
        for g in sg[:j + 1]:
            rr, typ = g['ev'][0], ev_type(g['ev'][1])
            if filled('SEV', rr, 11):
                dv = ref(sv, rr, 11)
            elif typ == 'SELL' and filled('SEV', rr, 33):
                dv = (ref(sv, rr, 33) - cash_x(g)).rnd()
            elif typ == 'SELL':
                p0, p1 = ref(sv, rr, 4), ref(sv, rr, 5)
                dv = -(xsum([cox(s, 9)] + dinv) * (p0 - p1) / p0).rnd()
            else:
                dv = -cash_x(g)
            dinv.append(dv)
        rr = sg[j]['ev'][0]
        p0, p1 = ref(sv, rr, 4), ref(sv, rr, 5)
        o = fs_['out'][j]
        nae = o['nafc'] * o['Re']
        for Ln in J['lines']:
            sub, a_ = Ln['e']['sub'] or '', Ln['e']['acct']
            if sub == '종속기업 자본 변동 제거' and a_ in fb['rows']:
                out[id(Ln)] = -(ref(FXt, fb['rows'][a_], 8) - (saq_x(s, a_) * rate_x(i, s, 'acq')).rnd())
            elif sub == '지배기업 장부 투자주식 변동 제거':
                out[id(Ln)] = -dinv[j].rnd()
            elif sub.startswith('지배기업 장부 처분손익 제거'):
                out[id(Ln)] = (cash_x(sg[j]) + dinv[j]).rnd()
            elif sub.startswith('비지배지분 조정 ='):
                out[id(Ln)] = -((X('1', 1) - p1) * (nae + o['kk']) - (X('1', 1) - p0) * nae).rnd()
            elif sub == '기타포괄손익누계 지배 몫 재귀속' and a_ in o['cum_a']:
                out[id(Ln)] = ((p1 - p0) * o['cum_a'][a_]).rnd()
            elif sub == '해외사업환산차이 누계 지배 몫 재귀속(이벤트일)':
                out[id(Ln)] = ((p1 - p0) * o['cta']).rnd()
        cap_lines(J, i, out)
        return out

    def ev_row(s, typ):
        return next(((rr, row) for rr, row in EVR.get(s, []) if _s(row[2]) == typ), (None, None))

    def d_disp(J, P, i):
        """처분(지배력 상실): 연결조정 잔액 = 같은 블록 처분 전 줄 합계, 처분일 순자산 = 회사 열, 잔여지분 = 지분변동 시트."""
        s = J['blk']
        c = co[s]
        if c.get('foreign'):
            rows_ = TRC.get((i, s, TECH))
            tech = xsum([ref(FXt, q_, 6) for q_ in rows_]) if rows_ else None
        else:
            tech = bal_x(s, TECH, i)
        lr, lrow = ev_row(s, '지배력상실')
        agg = lambda a: aj_cells(i, dict(O=s, D=a, S='<>처분'))
        out = {}
        for Ln in J['lines']:
            e = Ln['e']
            sub = e['sub'] or ''
            if sub == '연결조정 잔액 제거':
                out[id(Ln)] = -agg(e['acct'])
            elif sub == '처분일 순자산(재구성) 제거' and tech is not None:
                out[id(Ln)] = -tech
            elif lr is None:
                continue
            elif sub == '잔여지분 인식(상실일 공정가치)' and nb(lrow[27]):
                out[id(Ln)] = ref(names['SEV'], lr, 28).rnd()
            elif sub == '잔여지분 인식(상실 시점 장부금액 승계)' and tech is not None:
                accs = sorted({L['e']['acct'] for L in LINES[i] if L['e']['blk'] == s and L['e']['sec'] != '처분'
                               and L['e']['acct'] != c['inv_acct'] and (acc.get(L['e']['acct'], {}).get('type') in ('자산', '부채')
                                                                    or L['e']['acct'] == NCI_)})
                base = tech + xsum([agg(a_) for a_ in accs])
                out[id(Ln)] = (base * ref(names['SEV'], lr, 5) / ref(names['SEV'], lr, 4)).rnd()
            elif sub == '지배기업 장부 잔여지분 장부금액 대체':
                if len(lrow) > 31 and nb(lrow[31]):
                    out[id(Ln)] = -ref(names['SEV'], lr, 32).rnd()
                elif cox(s, 9) is not None:
                    out[id(Ln)] = -(cox(s, 9) * ref(names['SEV'], lr, 5) / ref(names['SEV'], lr, 4)).rnd()
        return out

    def d_step(J, P, i):
        """단계취득: 지분변동 시트 단계취득 행 칸."""
        s = J['blk']
        rr, row = ev_row(s, '단계취득')
        if rr is None:
            return {}
        sv = lambda j: ref(names['SEV'], rr, j) if (len(row) >= j and nb(row[j - 1])) else None
        z = X('0', 0)
        o = lambda j: sv(j) if sv(j) is not None else z
        con = _s(row[13]) == '관계기업'
        bv = sv(16) if sv(16) is not None else ((cox(s, 9) - ref(names['SEV'], rr, 6)) if cox(s, 9) is not None else None)
        G = None
        if bv is not None and sv(15) is not None:
            adj = (o(17) + o(21) + o(18) + o(22) - o(19)) if con else z
            G = (sv(15) - (bv - o(35).rnd() + adj)).rnd()
        subs = {'관계기업 기초 누적 지분법 조정(연결 이익잉여금)': o(17).rnd(), '관계기업 기타포괄손익 기초 누계': o(21).rnd(),
                '취득일 전 관계기업 지분법손익': o(18).rnd(), '취득일 전 관계기업 지분법손익(비현금 손익조정)': -o(18).rnd(),
                '취득일 전 관계기업 기타포괄손익': o(22).rnd()}
        out = {}
        prev = None
        eo = {id(e): k for k, e in enumerate(P['entries'])}
        oci_dest = any((Ln['e']['sub'] or '').startswith('재측정 차손익(FVOCI') for Ln in J['lines'])
        T = (o(21) + o(22) + (G if oci_dest else z)).rnd() if (G is not None or not oci_dest) else None
        for Ln in sorted(J['lines'], key=lambda L_: eo.get(id(L_['e']), 0)):
            sub = Ln['e']['sub'] or ''
            x = None
            if sub in subs:
                x = subs[sub]
            elif sub.startswith('취득일 전 관계기업 수취배당'):
                x = o(19).rnd()
            elif sub.startswith('이전 보유지분 재측정 =') and G is not None:
                x = G
            elif sub.startswith('재측정 차손익') or sub.startswith('단계취득 재측정 차손익'):
                x = -G if G is not None else None
            elif sub.startswith('이전 보유지분 기타포괄손익 ') and T is not None:
                x = T
            elif sub == '기타포괄손익 재분류' and T is not None:
                x = -T
            elif sub == '' and prev is not None:
                x = -prev
            if x is not None:
                out[id(Ln)] = x
            prev = x
        return out

    def d_carry(J, P, i):
        """첫 기간 개시(전기 이월): 전기 이월 분개 시트의 같은 회사·종류·계정·금액 행 참조."""
        out = {}
        used = set()
        for Ln in J['lines']:
            e = Ln['e']
            hit = next((rr for rr, s_, k_, a_, v_ in CARR if rr not in used and s_ == J['blk'] and k_ == J['kind'] and a_ == e['acct']
                        and isinstance(v_, (int, float)) and abs(v_ - e['amt']) <= 0.5), None)
            if hit is not None:
                used.add(hit)
                out[id(Ln)] = ref(names['SCAR'], hit, 4)
        return out

    def d_fx_open(J, P, i):
        return d_fx(J, P, i, recon=True)
    RECON = {**{k_: d_ict for k_ in ICT}, '미실현재고': d_ui_open, '취득관련원가': d_acx, '자본대체': d_recl, '별도손상환원': d_sep, '지분변동': d_ev_open,
             '영업권손상': d_imp_open, '외부차이이연법인세': d_ob_open,
             '미실현유형자산': lambda J, P, i: d_upe(J, P, i, recon=True), '투자자본상계': d_acq, 'PPA상각': d_ppa_open, '영업권상각': d_gwa_open, '비지배지분': d_nci_open, '환산': d_fx_open, '단계취득': d_step}
    DER = {**{k_: d_ict for k_ in ICT}, '수기조정': d_man, '취득관련원가': d_acx, '영업권손상': d_imp, '자본대체': d_recl, '별도손상환원': d_sep,
           '법인세상계표시': d_net, '외부차이이연법인세': d_ob, '지분법': d_eqm, '미실현유형자산': d_upe, '영업권상각': d_gwa, '환산': d_fx, '내부거래': d_ic, '배당': d_div, '미실현재고': d_ui, 'PPA상각': d_ppa, '비지배지분': d_nci, '투자자본상계': d_acq,
           '지분변동': d_ev, '처분': d_disp, '단계취득': d_step}
    # --- 쓰기
    for it_ in plan:
        if it_[0] == 'plabel':
            w.put(it_[1], 1, it_[2], bold=True)
        elif it_[0] == 'hdr':
            for j, h in enumerate(hd, 1):
                w.put(it_[1], j, h, hdr=True)
        elif it_[0] in ('blk', 'sec'):
            w.put(it_[1], 1, it_[2], bold=True)
        elif it_[0] == 'chk':
            rr, start = it_[1], it_[2]
            w.put(rr, 3, '대차차이')
            w.put(rr, 5, f'=SUM(E{start}:E{rr - 1})-SUM(F{start}:F{rr - 1})', num=True, fill=F_CHK, exp=0)
    for Ln in JL:
        e, rr = Ln['e'], Ln['r']
        J = Ln['J']
        t = acc.get(e['acct'], {}).get('type', '자산')
        cr = not e['amt'] > 0
        sep = Border(bottom=HAIR) if Ln is J['lines'][-1] else None
        pl_line = t in ('수익', '비용')
        vals = ['PL' if pl_line else 'BS', e['tag'], e['memo'] if Ln['li'] == 0 else None, e['acct'], None, None, e['sub']]
        for j, v in enumerate(vals, 1):
            w.put(rr, j, v, border=sep, indent=2 if (j == 4 and cr) else 0, wrap=j in (3, 7))
        cek = None
        if t.startswith('자본'):
            cek = '기초' if e['sec'] == '개시' else NCI_TAG.get(e.get('nci')) or ('기타포괄손익' if e.get('oci') else None) \
                or CE_KIND.get(e['kind']) or ('연결범위 변동' if e['sec'] == '취득시점' else None)
        for j, v in ((8, adj_type(e['kind'])), (9, J['jno']), (11, cek), (12, e.get('cf'))):
            w.put(rr, j, v, border=sep, align='center' if j in (8, 9) else None)
        if pl_line:
            w.put(rr, 10, f'=F{rr}-E{rr}', num=True, border=sep, val=-e['amt'])
        else:
            w.put(rr, 10, None, border=sep)
        for j, v in enumerate([e['kind'], Ps[Ln['i']]['label'], e['blk'], Ln['key'], e.get('nci') or None,
                               Ln['adj'] or None, e['sec'], Ln['dt'] or None, Ln['up'] or None, e.get('oci') or None], 13):
            w.put(rr, j, v, color=GRAY)
        for j in (5, 6):
            w.put(rr, j, None, num=True, fill=F_CALC, border=sep)
    for J in [J for J in {id(Ln['J']): Ln['J'] for Ln in JL}.values()]:
        i = J['i']
        P = Ps[i]
        der = {}
        fn = DER.get(J['kind'])
        if J['kind'] == '지분법환원':
            der = d_eqw(J, P, i)
        elif J['sec'] == '개시' and prev_fy(i) is not None:
            der = d_open(J, P, i)
            if J['kind'] in ICT:
                # 전기말 이월 합계와 다른 줄은 당기 입력의 기초 금액으로
                alt = d_ict(J, P, i)
                der = {id(Ln): (der.get(id(Ln)) if der.get(id(Ln)) is not None and abs(der[id(Ln)].v - Ln['e']['amt']) <= 0.5
                                else alt.get(id(Ln))) for Ln in J['lines']}
        elif J['sec'] == '개시' and CARR and all((Ln['e']['sub'] or '') == '전기말 연결조정 이월' for Ln in J['lines']):
            der = d_carry(J, P, i)
        elif J['sec'] == '개시':
            fn = RECON.get(J['kind'])
            der = fn(J, P, i) if fn is not None else {}
        elif fn is not None:
            der = fn(J, P, i)
        # 근거 수식이 엔진 금액과 같은 줄만 수식. 남는 줄 중 하나는 대차 차액(plug)
        good = {}
        for Ln in J['lines']:
            x = der.get(id(Ln))
            if x is not None and x.v == x.v and abs(x.v - Ln['e']['amt']) <= 0.5:
                good[id(Ln)] = x
        # 같은 분개의 다른 줄을 참조하는 수식은 그 줄도 수식일 때만 (대차 차액 줄을 참조하면 순환 참조)
        while True:
            bad_rows = [Ln['r'] for Ln in J['lines'] if id(Ln) not in good]
            drop = [k_ for k_, x in good.items()
                    if any(re.search(rf'(?<![A-Z$!:]){c_}{br}(?!\d)', x.f) for br in bad_rows for c_ in ('E', 'F'))]
            if not drop:
                break
            for k_ in drop:
                good.pop(k_)
        if _DBG and _DBG in J['kind']:
            for Ln in J['lines']:
                if id(Ln) not in good:
                    x = der.get(id(Ln))
                    print('[DBG]', J['kind'], Ln['r'], (J['memo'] or '')[:50], Ln['e']['acct'], Ln['e']['amt'], None if x is None else (x.v, x.f[:200]))
        rest = [Ln for Ln in J['lines'] if id(Ln) not in good]
        bal = sum(Ln['e']['amt'] for Ln in J['lines']) == 0
        plug = None
        if rest and bal and len(J['lines']) > 1:
            plug = next((Ln for Ln in rest if Ln['e']['plug']), rest[-1])
        first = J['sec'] == '개시' and prev_fy(i) is None
        cat = (f'첫 기간 개시: {J["kind"]}' if first else f'미완 분개: {J["kind"]}')
        for Ln in J['lines']:
            e, rr = Ln['e'], Ln['r']
            col = 5 if e['amt'] > 0 else 6
            sep = Border(bottom=HAIR) if Ln is J['lines'][-1] else None
            t_ = _BK.tried.setdefault(cat if id(Ln) not in good else f'수식: {J["kind"]}', [0, 0])
            t_[0] += 1
            if id(Ln) in good:
                x = good[id(Ln)]
                if e['amt'] < 0:
                    x = -x
                t_[1] += 1
                w.put(rr, col, '=' + x.f, num=True, fill=F_CALC, border=sep, exp=abs(e['amt']))
            elif Ln is plug:
                a, b = J['lines'][0]['r'], J['lines'][-1]['r']
                oth = 'F' if col == 5 else 'E'
                me = CL(col)
                parts = [f'SUM({oth}{a}:{oth}{b})']
                if rr > a:
                    parts.append(f'-SUM({me}{a}:{me}{rr - 1})')
                if rr < b:
                    parts.append(f'-SUM({me}{rr + 1}:{me}{b})')
                w.put(rr, col, '=' + ''.join(parts), num=True, fill=F_CALC, border=sep, exp=abs(e['amt']))
                g_ = w.ws.cell(rr, 7).value or ''
                if '대차 차액' not in g_:
                    w.ws.cell(rr, 7).value = (g_ + ' (대차 차액)').strip()
            else:
                w.put(rr, col, abs(e['amt']), num=True, fill=F_CALC, border=sep, cat=cat)
    tw = lambda col, lo, hi: max(lo, min(hi, max([_dw(c.value) + 2 for c in w.ws[col][4:] if isinstance(c.value, str)] + [0])))
    w.widths({'A': 7, 'B': tw('B', 14, 24), 'C': 40, 'D': tw('D', 22, 36) + 2, 'E': 17, 'F': 17, 'G': 30,
              'H': 13, 'I': 11, 'J': 16, 'K': 18, 'L': tw('L', 14, 30), 'M': 16, 'N': 10, 'O': 8, 'P': 30, 'Q': 10, 'R': 10, 'S': 10,
              'T': 16, 'U': 10, 'V': 10})
    w.ws.column_dimensions.group('M', 'V', hidden=True, outline_level=1)
    w.ws.sheet_properties.outlinePr.summaryRight = False
    w.ws.freeze_panes = f'A{(hdr_row or 4) + 1}'
    ptitle[w.ws.title] = (hdr_row or 4, hdr_row or 4)

    # NCI working 차이(재무상태표 비지배지분 셀은 공시BS 뒤에 채운다)
    # ================================================================ 7. 이연법인세_working
    w = W(sh['DT'], expect)
    title_row(w, '연결조정 이연법인세')
    r = 3
    refs['dt'] = {}
    for i, P in enumerate(Ps):
        w.put(r, 1, P['label'], bold=True)
        r += 1
        hd = ['범주', '기초', '취득', '당기손익', '기타포괄손익', '환산', '처분', '기말', '재계산', '차이']
        for j, h in enumerate(hd, 1):
            w.put(r, j, h, hdr=True)
        r += 1
        s0 = r
        for x in P['dt_rf']:
            w.put(r, 1, {'PPA': 'PPA 공정가치 차액', '미실현재고': '재고 미실현이익', '미실현유형자산': '유형자산 미실현이익', '외부차이': '종속기업 투자 일시적차이'}[x['cat']])
            for j, key in enumerate(('open', 'acq', 'pl', 'oci', 'fx', 'disp'), 2):
                fput(w, r, j, aj_sumifs(i, dict(T=f"{x['cat']}|{key}")), x[key], '미완 working: 이연법인세 롤포워드', num=True, fill=F_CALC)
            w.put(r, 8, f'=SUM(B{r}:G{r})', num=True, exp=x['close'])
            w.put(r, 9, x['expected'], num=True, fill=F_CALC, cat='엔진 독립 재계산: 이연법인세')
            w.put(r, 10, f'=H{r}-I{r}', num=True, fill=F_CHK, exp=0)
            r += 1
        if r > s0:
            refs['dt'][P['k']] = (f'SUM({q("DT")}!I{s0}:I{r - 1})', sum(x['expected'] for x in P['dt_rf']))
        r += 1
    w.widths({'A': 26})
    for j in range(2, 11):
        w.ws.column_dimensions[CL(j)].width = 16

    # ================================================================ 3. 현금흐름_working
    w = W(sh['CFW'], expect)
    CFWt = names['CFW']
    title_row(w, '연결현금흐름 합산')
    r = 3
    CFL = {}            # (기간, 줄 index) -> 행 ; ('open'|'fx', 기간) -> 행
    CFR = {}
    CFS = {}
    for rr, row in SR('SCF'):
        CFS.setdefault((_s(row[0]), _ival(row[1])), []).append((rr, row))
    CFI = {}
    CFX = {}            # 기간 -> CF내부거래 환율변동효과 행(M20)
    for rr, row in SR('SCFI'):
        if _s(row[2]) == '환율변동효과':
            CFX.setdefault(_ival(row[0]), []).append(rr)
            continue
        CFI.setdefault((_ival(row[0]), _s(row[3])), []).append((rr, row))
    cash_d = meta['cash_disc']
    divx = {}
    for i in range(nP):
        dl = [Ln for Ln in LINES[i] if Ln['e']['kind'] == '배당' and Ln['e']['sec'] == '당기' and Ln['e']['sub'] == '지배기업 배당금수익 제거']
        divx[i] = xsum([ref(AJt, Ln['r'], 5) for Ln in dl]) if dl else None
    for i, P in enumerate(Ps):
        cf = P['cf']
        w.put(r, 1, P['label'], bold=True)
        r += 1
        if cf.get('omitted'):
            w.put(r, 1, '현금흐름 입력 없음: 연결 현금흐름표 미작성')
            r += 2
            continue
        cos = P['scope']
        hd = ['활동', '구분', '항목'] + [co[c]['name'] for c in cos] + ['단순합산', '내부거래 제거', '손익조정 상쇄', '연결범위 변동', '연결']
        for j, h in enumerate(hd, 1):
            w.put(r, j, h, hdr=True)
        r += 1
        s0 = r
        nc = len(cos)
        seen_item = set()
        evt_src = []
        rax = {c: (rate_x(i, c, 'ra') if co[c].get('foreign') and c != meta['parent'] else X('1', 1)) for c in cos}
        # 연결범위 변동 근거: 연결태그 행(종속취득대가·종속처분대가·지분거래)은 제 줄에서 빼고, 순현금흐름 줄에 대가 + 취득 현금(- 처분 현금)
        n_ln = len(cf['lines'])
        fr_ = s0 + n_ln
        o_row, b_row = fr_ + 1, fr_ + 4
        F0, d1 = D_(P['fy_start']), D_(P['date'])
        acqs = [c for c in cos[1:] if D_(co[c]['acq']) >= F0]
        disps = [c for c in cos[1:] if co[c].get('disp') and F0 <= D_(co[c]['disp']) <= d1]
        evs_ = [c for c in cos[1:] if any(F0 <= _dd(row[1]) <= d1 and _s(row[2]) not in ('지배력상실', '단계취득') for _, row in EVR.get(c, []))]
        org = {}
        tot = {'acq': [], 'disp': [], 'eq': []}
        paid = {}                 # (acq|disp, 회사) -> [(구분, 금액)]: 대상회사별 연결태그 줄
        for c in cos:
            for rr, row in CFS.get((c, i + 1), []):
                tg, tgt = _s(row[6]), _s(row[7])
                kind = None
                if tg == '종속취득대가':
                    named = {_s(q[7]) for _, q in CFS.get((c, i + 1), []) if _s(q[6]) == tg}
                    sub_ = tgt if tgt in acqs else None if tgt else next((x_ for x_ in acqs if x_ not in named), None)
                    kind = 'acq' if sub_ else None
                elif tg == '종속처분대가' and (tgt in disps or (not tgt and disps)):
                    kind, sub_ = 'disp', tgt or disps[0]
                elif tg == '지분거래' and c == meta['parent'] and (tgt in evs_ or (not tgt and evs_)):
                    kind = 'eq'
                if kind is None:
                    continue
                v = (ref(names['SCF'], rr, 6) * rax[c]).rnd()
                org.setdefault((_s(row[2]), _s(row[3]), _s(row[4])), []).append(-v)
                tot[kind].append(v)
                if kind != 'eq':
                    paid.setdefault((kind, sub_), []).append((_s(row[3]), v))
        cpos = {c: 4 + j for j, c in enumerate(cos)}
        acash = xsum([X(f'{CL(cpos[c])}{o_row}', cf['open_cos'].get(c, 0)) for c in acqs])
        # 순현금흐름 줄(구분별) = 대상회사별 대가 + 취득 현금(- 처분 현금) + 투자주식에 자본화된 취득관련원가(영업활동으로 옮긴 몫)
        net = {}
        for kind, subs_, row_, vals_, sg in (('acq', acqs, o_row, cf['open_cos'], 1), ('disp', disps, b_row, cf['close_cos'], -1)):
            for c in subs_:
                cash = X(f'{CL(cpos[c])}{row_}', vals_.get(c, 0))
                ps_ = paid.get((kind, c)) or [('연결범위변동', None)]
                for n_, (g_, v) in enumerate(ps_):
                    parts = ([v] if v is not None else []) + ([cash if sg > 0 else -cash] if n_ == 0 else [])
                    if kind == 'acq' and n_ == 0 and v is not None and (P['info'][c].get('acq_cost')) and acx_x(c) is not None:
                        parts.append(acx_paid(c) or acx_x(c))
                    net.setdefault(g_, {}).setdefault(kind, []).extend(parts)
        eqt = []
        if tot['eq']:
            eqt.append(xsum(tot['eq']))
            if EVKS.get(i):
                eqt.append(xsum(tot['eq']) - xsum([ref(NCIt, rr_, 15) for rr_ in EVKS[i]]))     # 자본 변동 이벤트 납입분은 내부거래 제거

        def scope_cands(ln):
            by = net.get(ln['grp'], {}) if ln['act'] == '투자' else {}
            one = [xsum(v) for v in by.values()] + ([xsum([x_ for v in by.values() for x_ in v])] if len(by) > 1 else [])
            return [X('0', 0)] + one + eqt + [a_ + b_ for a_ in one for b_ in eqt]
        divs_ = [ref(names['SDV'], rr, 5) for rr, row in SR('SDV') if _ival(row[0]) == i + 1 and _s(row[1]) in cos[1:]
                 and (_s(row[2]) == meta['parent'] or _s(row[2]) in cos) and common_div(row)]
        dvx = xsum(divs_) if divs_ else None
        for li, ln in enumerate(cf['lines']):
            w.put(r, 1, ln['act'])
            w.put(r, 2, ln['grp'])
            w.put(r, 3, ln['item'])
            for j, c in enumerate(cos):
                rows_ = [(rr, row) for rr, row in CFS.get((c, i + 1), []) if _s(row[3]) == ln['grp'] and _s(row[4]) == ln['item']
                         and _s(row[2]) != '기초현금']
                rows_ = [x_ for x_ in rows_ if _s(x_[1][2]) == ln['act']] or rows_
                x = xsum([(ref(names['SCF'], rr, 6) * rax[c]).rnd() for rr, _ in rows_]) if rows_ and rax[c] is not None else None
                if (cf['cos'].get(c) or {}).get('ni_tr') is not None and len(rows_) == 1 and (i, c) in pl_ni_cell \
                        and '당기순이익' in (_s(rows_[0][1][6]), _s(rows_[0][1][4])):
                    x = pl_ni_cell[(i, c)]      # 해외 종속기업 당기순이익 줄 = 정산표 손익계산서 그 회사 환산 순이익(끝전은 환율변동효과)
                fput(w, r, 4 + j, x, ln['cos'].get(c, 0), '미완 working: 회사 현금흐름', num=True, fill=F_CALC)
            w.put(r, 4 + nc, f'=SUM({CL(4)}{r}:{CL(3 + nc)}{r})', num=True, val=ln['sum'])
            # 내부거래 제거: CF내부거래 입력 + 종속기업 배당 지배 수취분(조정분개 배당 줄)
            ex = xsum([(-ref(names['SCFI'], rr, 5)).rnd() for rr, row in CFI.get((i + 1, ln['item']), [])])
            cands = [ex] + ([ex - divx[i], ex + divx[i]] if divx[i] is not None else []) + ([ex - dvx, ex + dvx] if dvx is not None else [])
            if EVKS.get(i):
                evc = xsum([ref(NCIt, rr_, 15) for rr_ in EVKS[i]])       # 자본 변동 이벤트 지배기업 납입(수취 +)
                cands += [ex + evc, ex - evc]
                # 해외 종속기업 증자·감자: 회사 줄(평균환율)을 거래일 환율로 바로잡는다
                for j, c in enumerate(cos):
                    if not co[c].get('foreign'):
                        continue
                    tagr = [rr for rr, row in CFS.get((c, i + 1), []) if _s(row[6]) == '지분거래']
                    evr = [(rr, row) for rr, row in EVR.get(c, []) if F0 <= _dd(row[1]) <= d1 and ev_type(row) in CAPITAL and filled('SEV', rr, 8) and _s(row[6]).upper() == 'Y']
                    if not tagr or not evr or ln['item'] != _s(dict(CFS[(c, i + 1)])[tagr[0]][4]):
                        continue
                    kf = lambda rr: cell_x('SEV', rr, 8)
                    rw = xsum([kf(rr) * (ref(names['SEV'], rr, 9) if filled('SEV', rr, 9) else rax[c]) for rr, _ in evr]) / xsum([kf(rr) for rr, _ in evr])
                    dl_ = (xsum([ref(names['SCF'], rr, 6) for rr in tagr]) * rw).rnd() - X(f'{CL(4 + j)}{r}', ln['cos'].get(c, 0))
                    if abs(dl_.v) > 0.5:
                        hit_ = next((x_ + dl_ for x_ in cands if abs(x_.v + dl_.v - ln['elim']) <= 0.5), None)
                        if hit_ is not None:
                            cands.append(hit_)
                            evt_src.append(dl_)
            fput(w, r, 5 + nc, next((x_ for x_ in cands if abs(x_.v - ln['elim']) <= 0.5), None), ln['elim'],
                 '미완 working: 내부 현금흐름 제거', num=True, fill=F_CALC)
            # 손익조정 상쇄: 조정분개 손익 줄 중 현금흐름 구분이 이 항목인 금액, 당기순이익 줄은 조정분개 손익 합계의 반대
            px = None
            if ln['act'] == '영업' and ln['item'] not in seen_item:
                px = aj_sumifs(i, dict(A='PL', L=ln['item']))
                if ln['grp'] == '당기순이익' or ln['item'] == '당기순이익':
                    px = px - aj_sumifs(i, dict(A='PL'))
                seen_item.add(ln['item'])
                if ln['item'] == '취득관련원가 미지급분':
                    px = xsum([acx_x(c) - acx_paid(c) for c in acqs if P['info'][c].get('acq_cost') and acx_x(c) is not None and acx_paid(c) is not None])
            fput(w, r, 6 + nc, px, ln['plx'], '미완 working: 손익조정 상쇄', num=True, fill=F_CALC)
            base_ = xsum(org.get((ln['act'], ln['grp'], ln['item']), []))
            sx_ = next((base_ + t_ for t_ in scope_cands(ln) if abs(base_.v + t_.v - ln['scope']) <= 0.5), None)
            fput(w, r, 7 + nc, sx_, ln['scope'], '미완 working: 연결범위 변동 현금', num=True, fill=F_CALC)
            w.put(r, 8 + nc, f'=SUM({CL(4 + nc)}{r}:{CL(7 + nc)}{r})', num=True, exp=ln['cons'])
            CFL[(i, li)] = r
            r += 1
        w.put(r, 3, '활동 합계', bold=True)
        for j in range(4, 9 + nc):
            w.put(r, j, '=' + _sum(CL(j), s0, r - 1), num=True, bold=True)
        _rule(w.ws, r, 1, 8 + nc)
        w.ws.cell(r, 8 + nc).number_format = NUM
        expect.append((w.ws.title, f'{CL(8 + nc)}{r}', cf['flows']))
        fr = r
        r += 1
        w.put(r, 3, '기초 현금')
        for j, c in enumerate(cos):
            rows_ = [rr for rr, row in CFS.get((c, i + 1), []) if _s(row[2]) == '기초현금']
            pi = prev_fy(i)
            acq_in = c != meta['parent'] and D_(co[c]['acq']) >= D_(P['fy_start'])
            if c == meta['parent'] or not co[c].get('foreign'):
                ro = X('1', 1)
            elif acq_in:
                ro = cox(c, 10)
            elif pi is not None:
                ro = rate_x(pi, c, 'rc')
            else:
                ro = rate_x(i, c, 'ro')
            x = (xsum([ref(names['SCF'], rr, 6) for rr in rows_]) * ro).rnd() if rows_ and ro is not None else None
            fput(w, r, 4 + j, x, cf['open_cos'].get(c, 0), '미완 working: 회사 기초 현금', num=True, fill=F_CALC)
        w.put(r, 4 + nc, f'=SUM({CL(4)}{r}:{CL(3 + nc)}{r})', num=True, val=sum(cf['open_cos'].values()))
        fput(w, r, 7 + nc, -X(f'SUM({",".join(f"{CL(cpos[c])}{r}" for c in acqs)})', acash.v) if acqs else None, cf['open_adj'],
             '미완 working: 연결범위 변동 현금', num=True, fill=F_CALC)
        w.put(r, 8 + nc, f'={CL(4 + nc)}{r}+{CL(7 + nc)}{r}', num=True, val=cf['opening'] + cf['open_adj'])
        orow = r
        CFL[('open', i)] = r
        r += 1
        xrow = r
        brow = r + 2
        w.put(r, 3, '환율변동효과')
        for j, c in enumerate(cos):
            cc = CL(4 + j)
            w.put(r, 4 + j, f'={cc}{brow}-{cc}{orow}-{cc}{fr}', num=True, fill=F_CALC, val=cf['fx_cos'].get(c, 0))
        w.put(r, 4 + nc, f'=SUM({CL(4)}{r}:{CL(3 + nc)}{r})', num=True, val=cf['fx'])
        fxe_ = [ref(names['SCFI'], rr, 5).rnd() for rr in CFX.get(i + 1, [])]
        if evt_src or fxe_:
            xx_ = -xsum(list(evt_src or []) + fxe_)
            w.put(r, 5 + nc, '=' + xx_.f, num=True, fill=F_CALC, val=xx_.v)
        w.put(r, 8 + nc, f'={CL(4 + nc)}{r}+{CL(5 + nc)}{r}', num=True, exp=cf['fx'])
        CFL[('fx', i)] = r
        r += 1
        w.put(r, 3, '기말 현금', bold=True)
        CFR[i] = dict(s0=s0, fr=fr, o=orow, x=xrow, c=r, nc=nc)
        for j, c in enumerate(cos):
            cc = CL(4 + j)
            w.put(r, 4 + j, f'={cc}{fr}+{cc}{orow}+{cc}{xrow}', num=True, bold=True, exp=cf['close_cos'].get(c, 0))
        cc = CL(8 + nc)
        w.put(r, 8 + nc, f'={cc}{fr}+{cc}{orow}+{cc}{xrow}', num=True, bold=True, exp=cf['closing'])
        _rule(w.ws, r, 1, 8 + nc)
        r += 1
        w.put(r, 3, '재무상태표 현금')
        for j, c in enumerate(cos):
            disposed = bool(co[c].get('disp')) and D_(P['fy_start']) <= D_(co[c]['disp']) <= D_(P['date'])
            xs = [bal_x(c, a, i) for a in meta['acc_order'] if acc[a]['disc'] == cash_d and (c, a, i) in BAL]
            rc_ = (rate_x(i, c, 'rc') if co[c].get('foreign') and c != meta['parent'] else X('1', 1))
            x = (xsum(xs) * rc_).rnd() if xs and rc_ is not None and not disposed else None
            if disposed and cox(c, 14) is not None:
                x = (cox(c, 14) * (cox(c, 13) if co[c].get('foreign') else X('1', 1))).rnd() if (not co[c].get('foreign') or cox(c, 13) is not None) else None
            fput(w, r, 4 + j, x, cf['close_cos'].get(c, 0), '미완 working: 회사 기말 현금', num=True, fill=F_CALC)
        n_ = wk_disc.get(('BS', cash_d))
        fput(w, r, 8 + nc, wk_x('BS', i, n_) if n_ is not None else None, cf['bs_cash'], '미완 working: 연결 현금', num=True, fill=F_CALC)
        r += 1
        w.put(r, 3, '차이')
        for j in list(range(len(cos))) + [4 + nc]:
            cc = CL(4 + j)
            w.put(r, 4 + j, f'={cc}{r - 2}-{cc}{r - 1}', num=True, fill=F_CHK, exp=0)
        r += 2
    w.widths({'A': 8, 'B': 14, 'C': 34})
    for j in range(4, 40):
        w.ws.column_dimensions[CL(j)].width = 17

    # ================================================================ 공시BS
    def disc_x(part, i, ds):
        ns = [wk_disc[(part, d)] for d in ds if (part, d) in wk_disc]
        return xsum([wk_x(part, i, n) for n in ns]) if ns else None
    nci_ni_x = {i: -aj_sumifs(i, dict(D=NCI_, Q='NI')) for i in range(nP)}
    ctx = dict(disc_x=disc_x, nci_leaf=lambda i: (wk_x('BS', i, acct_row[NCI_]) if NCI_ in acct_row else None),
               nci_ni=nci_ni_x)
    outs = {'BS': [], 'PL': [], 'CF': []}
    w = W(sh['BS'], expect, plain=True)
    H = _disc_head(w, TT['BS'], Ps, meta, False, dc.ncol, dc)
    bs_cells = {}
    if fixed:
        _fixed(w, form['bs'], Ps, 'bs', bs_cells, H, dc, outs['BS'], ctx)
    else:
        _bs_dynamic(w, Ps, meta, form, bs_cells, H, dc, outs['BS'], ctx)
    _disc_widths(w, dc, H)
    ptitle[w.ws.title] = (1, H)
    BSN = q('BS')
    # 비지배지분 working 차이
    wn = W(sh['NCI'], expect)
    for i, P in enumerate(Ps):
        rr = NCIB[('diff', i)]
        if ('NCI', P['k']) in bs_cells:
            wn.put(rr, 10, f'=J{rr - 1}-{BSN}!{bs_cells[("NCI", P["k"])]}', num=True, fill=F_CHK, exp=0)

    # ================================================================ 공시PL
    w = W(sh['PL'], expect, plain=True)
    H = _disc_head(w, TT['PL'], Ps, meta, True, dc.ncol, dc)
    if fixed:
        pl_rows = _fixed(w, form['pl'], Ps, 'pl', {}, H, dc, outs['PL'], ctx)
        ni_row = pl_rows['당기순이익']
    else:
        ni_row, own_row, nci_row = _pl_dynamic(w, Ps, form, H, dc, outs['PL'], ctx)
    _disc_widths(w, dc, H)
    ptitle[w.ws.title] = (1, H)
    PLN = q('PL')
    PLt = names['PL']
    pl_ni = {i: f'{PLN}!{CL(dc.t(i))}{ni_row}' for i in range(nP)}
    chk_n = next(n for n in L['PL'] if n is not None and n['kind'] == 'chk')
    for i in range(nP):
        col = CL(cms[i]['연결'])
        W(sh[('WP', i)], expect).put(chk_n['r'], cms[i]['연결'], f'={col}{L["ni"]["r"]}-{pl_ni[i]}', num=True, fill=F_CHK, exp=0)
    own_ni_x, nci_ni_c = {}, {}
    for i, P in enumerate(Ps):
        if fixed:
            ko = next((n['key'] for n in form['pl'] if n['type'] == 'value' and n.get('src') == 'own_ni'), None)
            kn = next((n['key'] for n in form['pl'] if n['type'] == 'value' and n.get('src') == 'nci_ni'), None)
            own_ni_x[i] = ref(PLt, pl_rows[ko], dc.t(i)) if ko else None
            nci_ni_c[i] = ref(PLt, pl_rows[kn], dc.t(i)) if kn else None
        else:
            own_ni_x[i] = ref(PLt, own_row, dc.t(i))
            nci_ni_c[i] = ref(PLt, nci_row, dc.t(i))

    # ================================================================ 공시CI
    C = form['ci']
    CIt = names['CI']
    w = W(sh['CI'], expect, plain=True)
    H = _disc_head(w, TT['CI'], Ps, meta, True, dc.ncol, dc)
    r = H + 1
    lab, ind = _lab(C['ni'])
    w.put(r, 1, lab, bold=True, indent=ind)
    for i, P in enumerate(Ps):
        w.put(r, dc.t(i), f'={pl_ni[i]}', num=True, bold=True, val=P['fs']['ni'])
    ni_r = r
    r += 1
    lab, ind = _lab(C['oci'])
    w.put(r, 1, lab, bold=True, indent=ind)
    oci_r = r
    r += 1
    oci_discs = list(dict.fromkeys(d for P in Ps for d in P['fs']['ci']['oci']))
    groups = ((C['grp_reclass'], True), (C['grp_noreclass'], False)) if C['groups'] else ((None, None),)
    split = C.get('nci_oci_pos', 'end') == 'group' and C['groups']
    nci_done = False
    item_ind = 2 if C['groups'] else 1

    def nci_part(P, flag):
        g = P['fs']['ci'].get('oci_nci_grp')
        if g is None:
            return P['fs']['ci']['oci_nci'] if flag else 0
        return g['reclass' if flag else 'noreclass']
    nci_oci_x = {i: -aj_sumifs(i, dict(D=NCI_, Q='OCI')) - xsum([aj_sumifs(i, dict(O=s_, D=NCI_, Q='TR')) for s_ in Ps[i]['scope'][1:]
                                                               if tr_tgt(i, s_) and (Ps[i].get('info', {}).get(s_) or {}).get('dre')] or [X('0', 0)])
                 for i in range(nP)}

    def oci_src_x(i, d, accs):
        """첫 기간 지배 몫 기타포괄손익(공시계정 d)을 원천별로 더한다: 지배기업 변동(기초를 알 때), 종속기업 변동, 당기 조정분개
        (지분변동 재귀속, 단계취득·처분 이익잉여금 대체 제외). 지배기업 기초를 모르면 엔진과 같이 지배기업 변동은 0."""
        parts = []
        known = any(k_.startswith('parent_eq|') for k_ in CSTR)
        for a_ in accs:
            if known:
                parts.append((cst_x(f'parent_eq|{a_}') or X('0', 0)) - (bal_x(meta['parent'], a_, i) or X('0', 0)))
            for s_ in Ps[i]['scope'][1:]:
                if not Ps[i]['tr'].get(s_, {}).get('fc', {}).get(a_) and not (a_ == CTA_ and co[s_].get('foreign')) \
                        and cst_x(f'subs|{s_}|eq_hist|{a_}') is None:
                    continue
                o_ = X('0', 0) if D_(co[s_]['acq']) >= D_(Ps[i]['fy_start']) else eq_was_x(i, s_, a_)
                if o_ is None:
                    return None
                parts += [o_, -eq_now_x(i, s_, a_)]
            parts.append(-aj_sumifs(i, dict(D=a_, S='<>개시')))
            for cr in (dict(V='EQTX'), dict(V='STEP_TR'), dict(S='처분', V='<>RECYCLE')):
                x_ = aj_sumifs(i, {'D': a_, 'S': '<>개시', **cr})
                if abs(x_.v) > 0.004:
                    parts.append(x_)
        return xsum([x_ for x_ in parts if x_.f not in ('0', '-0')] or [X('0', 0)])

    def oci_nr_x(i):
        """비지배 몫 기타포괄손익 중 재분류되지 않는 항목: 비지배지분 분개의 그 계정 줄 + 이익잉여금 대체의 비지배 몫."""
        accs = [a_ for a_ in meta['acc_order'] if acc[a_]['type'] == '자본-OCI누계' and not meta['disc_cls'].get(acc[a_]['disc'], {}).get('recycle', True)]
        tr_ = [s_ for s_ in Ps[i]['scope'][1:] if tr_tgt(i, s_) and (Ps[i].get('info', {}).get(s_) or {}).get('dre')]
        return xsum([aj_sumifs(i, dict(D=a_, M='비지배지분', S='<>개시')) for a_ in accs]
                    + [-aj_sumifs(i, dict(O=s_, D=NCI_, Q='TR')) for s_ in tr_])

    peq_type = lambda a_: acc.get(a_, {}).get('type', '')

    def peq_x(i, d, oci):
        """지배기업자본변동 시트 중 이익잉여금과 다른 자본 사이 대체의 이익잉여금 증가액. oci: 상대가 기타포괄손익누계(공시계정 d, 공란 = 전부), 아니면 자본-기타."""
        out = []
        for rr, row in SR('SPEQ'):
            if _ival(row[0]) != i + 1:
                continue
            a_, b_ = _s(row[2]), _s(row[3])
            for q_, sg in ((a_, 1), (b_, -1)):
                oth = b_ if sg > 0 else a_
                if peq_type(oth) == '자본-이익잉여금' and peq_type(q_) == ('자본-OCI누계' if oci else '자본-기타') and (d is None or acc[q_]['disc'] == d):
                    x_ = ref(names['SPEQ'], rr, 5)
                    out.append(x_ if sg > 0 else -x_)
        return xsum(out) if out else None

    def re_direct_x(i):
        """지배기업 이익잉여금 직접 변동(증가 +): 전기말과 당기말 마감전 잔액 차이 + 지배기업 배당 - 지분법이익잉여금변동."""
        pi, z, out = prev_fy(i), X('0', 0), []
        for a_ in meta['acc_order']:
            if peq_type(a_) != '자본-이익잉여금':
                continue
            was = bal_x(meta['parent'], a_, pi) if pi is not None else cst_x(f'parent_eq|{a_}')
            now = bal_x(meta['parent'], a_, i)
            out += [x_ for x_ in (was, -now if now is not None else None) if x_ is not None]
        if pi is not None:
            out += [bal_x(meta['parent'], a_, pi) for a_ in meta['acc_order'] if is_pl(a_) and (meta['parent'], a_, pi) in BAL]     # 전기 순이익 마감
        out += [ref(names['SDV'], rr, 4) for rr, row in SR('SDV') if _s(row[1]) == meta['parent'] and _ival(row[0]) == i + 1]
        for s_ in Ps[i]['scope'][1:]:
            a_, b_ = eqw_x(s_, i, 9), eqw_x(s_, i, 10)
            if a_ is not None and b_ is not None:
                out.append(a_ - b_)
        return xsum(out) if out else z

    def pick(eng, base, adds):
        """base 또는 base 에 자동 판정 대체 금액을 더한 식 중 엔진 값과 같은 것."""
        base = base if base is not None else X('0', 0)
        return next((x_ for x_ in [base] + [base + y for y in adds] if x_.v == x_.v and abs(x_.v - eng) <= 0.5), base)

    def oci_item_x(i, d, part):
        x = oci_item0_x(i, d, part)
        if x is None or part != 'gen':
            return x
        y = peq_x(i, d, True)
        if y is not None:
            return x + y
        if any(_ival(row[0]) == i + 1 for _, row in SR('SPEQ')) or not any((Ps[i]['fs']['ce']['mv'].get('transfer') or {}).values()):
            return x
        return pick(Ps[i]['fs']['ci']['oci'].get(d, {}).get('gen', 0), x, [re_direct_x(i)])

    def oci_item0_x(i, d, part):
        """지배 몫 기타포괄손익(공시계정 d): 직전 기간이 같은 실행에 있으면 연결 누계 변동에서 비지배·대체 몫을 뺀 값."""
        pi = prev_fy(i)
        n = wk_disc.get(('BS', d))
        if n is None:
            return None
        accs = [a_ for a_ in meta['acc_order'] if acc[a_]['disc'] == d]
        rcy = xsum([aj_sumifs(i, dict(D=a_, V='RECYCLE')) for a_ in accs] or [X('0', 0)])
        if part == 'recycle':
            return -rcy
        soeq = [rr for rr, row in SR('SOEQ') if _ival(row[0]) == i + 1 and (_s(row[1]) == d or acc.get(_s(row[1]), {}).get('disc') == d)]
        if pi is None and Ps[i]['fs']['ce'].get('src') == '이월' and 'SOEQ' in IN:
            # 첫 기간, 개시자본 이월: 기초 = 개시자본 연결 기타포괄손익누계(공시계정)
            base = wk_x('BS', i, n) - (xsum([ref(names['SOEQ'], rr, 3) for rr in soeq]) if soeq else X('0', 0))
        elif pi is None and Ps[i]['fs']['ce'].get('src') == '이월' and any(k_.startswith('cons_eq|') for k_ in CSTR):
            # 첫 기간, 전기 이월 상태: 기초 = 전기말 연결 기타포괄손익누계(공시계정)
            base = wk_x('BS', i, n) - (cst_x(f'cons_eq|{d}') or X('0', 0))
        elif pi is None:
            # 첫 기간: 기초 = 해외 종속기업 재구성 기초 환산차이 + 개시 조정분개(환산차이 계정만 있는 공시계정)
            if any(a_ != CTA_ for a_ in accs):
                x = oci_src_x(i, d, accs)
                trs = [own_tr_x(i, s_) for s_ in Ps[i]['scope'][1:] if tr_tgt(i, s_) == d and (Ps[i].get('info', {}).get(s_) or {}).get('dre')]
                return None if x is None or any(x_ is None for x_ in trs) else xsum([x, rcy] + trs) if rcy.v else xsum([x] + trs)
            ops = [cta_open_x(i, s_) for s_ in Ps[i]['scope'][1:] if co[s_].get('foreign') and D_(co[s_]['acq']) < D_(Ps[i]['fy_start'])]
            if any(x_ is None for x_ in ops):
                return None
            base = wk_x('BS', i, n) + xsum(ops) + aj_sumifs(i, dict(D=CTA_, S='개시'))
        else:
            base = wk_x('BS', i, n) - wk_x('BS', pi, n)
        # 기타포괄손익 밖 변동(지분변동 재귀속, 단계취득·처분 이익잉여금 대체)과 재분류조정은 지배 몫 발생액에서 뺀다
        # 첫 기간 개시분개의 재귀속 줄(해외 첫 기간 전 지분변동 재구성)은 기초 잔액에 이미 들어 있어 발생액에서 빼지 않는다
        exc = [aj_sumifs(i, dict(D=a_, V=t_) | (dict(S='<>개시') if pi is None else {})) for a_ in accs for t_ in ('EQTX', 'STEP_TR')] \
            + [aj_sumifs(i, dict(D=a_, S='처분', V='<>RECYCLE')) for a_ in accs]
        exc = [x_ for x_ in exc if abs(x_.v) > 0.004]
        base = base + rcy + xsum(exc) if exc else base + rcy
        trs = [own_tr_x(i, s_) for s_ in Ps[i]['scope'][1:] if tr_tgt(i, s_) == d and (Ps[i].get('info', {}).get(s_) or {}).get('dre')]
        if any(x_ is None for x_ in trs):
            return None
        return base + xsum(trs) if trs else base
    gno = 0
    item_rows = []
    nci_rows = []
    for gi, (grp, flag) in enumerate(groups):
        ds = [d for d in oci_discs if flag is None
              or any(P['fs']['ci']['oci'].get(d, {}).get('reclass', True) == flag for P in Ps if d in P['fs']['ci']['oci'])]
        has_nci = split and any(nci_part(P, flag) for P in Ps)
        if not ds and not has_nci:
            continue
        if grp:
            gno += 1
            w.put(r, 1, f'{gno}. {grp}' if fixed else grp, indent=1)
            r += 1
        for d in ds:
            w.put(r, 1, f'{d} (지배)', indent=item_ind)
            for i, P in enumerate(Ps):
                fput(w, r, dc.d(i), oci_item_x(i, d, 'gen'), P['fs']['ci']['oci'].get(d, {}).get('gen', 0),
                     '미완 공시: 기타포괄손익 지배 몫', num=True)
            item_rows.append(r)
            r += 1
            if any(P['fs']['ci']['oci'].get(d, {}).get('recycle', 0) for P in Ps):
                w.put(r, 1, f'{d} 재분류조정 (지배)', indent=item_ind)
                for i, P in enumerate(Ps):
                    fput(w, r, dc.d(i), oci_item_x(i, d, 'recycle'), P['fs']['ci']['oci'].get(d, {}).get('recycle', 0),
                         '미완 공시: 기타포괄손익 재분류', num=True)
                item_rows.append(r)
                r += 1
        if has_nci:
            w.put(r, 1, _lab(C['nci_oci'])[0], indent=item_ind)
            for i, P in enumerate(Ps):
                g_ = P['fs']['ci'].get('oci_nci_grp')
                one = g_ is None or not g_.get('noreclass' if flag else 'reclass')
                nx_ = nci_oci_x[i] if one and (flag or g_ is not None) else oci_nr_x(i) if not flag else nci_oci_x[i] - oci_nr_x(i)
                fput(w, r, dc.d(i), nx_, nci_part(P, flag),
                     '미완 공시: 기타포괄손익 비지배 몫', num=True)
            item_rows.append(r)
            nci_rows.append(r)
            r += 1
            nci_done = True
    if not nci_done:
        w.put(r, 1, _lab(C['nci_oci'])[0], indent=item_ind)
        for i, P in enumerate(Ps):
            fput(w, r, dc.d(i), nci_oci_x[i], P['fs']['ci']['oci_nci'], '미완 공시: 기타포괄손익 비지배 몫', num=True)
        item_rows.append(r)
        nci_rows.append(r)
        r += 1
    own_items = [x for x in item_rows if x not in nci_rows]
    for i, P in enumerate(Ps):
        w.put(oci_r, dc.t(i), '=' + _plus(CL(dc.d(i)), item_rows), num=True, bold=True, exp=P['fs']['ci']['oci_total'])
    lab, ind = _lab(C['tci'])
    w.put(r, 1, lab, bold=True, indent=ind)
    tci_r = r
    for i, P in enumerate(Ps):
        w.put(r, dc.t(i), f'={CL(dc.t(i))}{ni_r}+{CL(dc.t(i))}{oci_r}', num=True, bold=True, exp=P['fs']['ci']['tci'])
    _rule(w.ws, r, 1, dc.ncol, top=True, dbl=True)
    r += 1
    lab, ind = _lab(C['own'])
    w.put(r, 1, lab, indent=ind)
    for i, P in enumerate(Ps):
        x = own_ni_x[i] + X(_plus(CL(dc.d(i)), own_items), P['fs']['ci']['own_tci'] - P['fs']['own_ni']) if own_ni_x[i] is not None else None
        fput(w, r, dc.t(i), x, P['fs']['ci']['own_tci'], '미완 공시: 포괄손익 귀속', num=True)
    r += 1
    lab, ind = _lab(C['nci'])
    w.put(r, 1, lab, indent=ind)
    for i, P in enumerate(Ps):
        x = nci_ni_c[i] + X(_plus(CL(dc.d(i)), nci_rows), P['fs']['ci']['nci_tci'] - P['fs']['nci_ni']) if nci_ni_c[i] is not None else None
        fput(w, r, dc.t(i), x, P['fs']['ci']['nci_tci'], '미완 공시: 포괄손익 귀속', num=True)
    r += 2
    w.put(r, 1, '귀속차이')
    CIR = dict(ni=ni_r, oci=oci_r, tci=tci_r, own=r - 3, nci=r - 2)
    for i in range(nP):
        c_ = CL(dc.t(i))
        w.put(r, dc.t(i), f'={c_}{tci_r}-{c_}{r - 3}-{c_}{r - 2}', num=True, fill=F_CHK, exp=0)
    _disc_widths(w, dc, H)
    ptitle[w.ws.title] = (1, H)
    ci_rows = dict(item_rows=item_rows, nci_rows=nci_rows, own=own_items)
    ci_disc_row, ci_rcy_row = {}, {}
    rr = H + 1
    for row in w.ws.iter_rows(min_row=H + 1, max_row=w.ws.max_row, max_col=1):
        v = row[0].value
        if isinstance(v, str) and v.endswith(' 재분류조정 (지배)'):
            ci_rcy_row[v[:-11]] = row[0].row
        elif isinstance(v, str) and v.endswith(' (지배)'):
            ci_disc_row[v[:-5]] = row[0].row

    CED, CEC, CEO = {}, {}, {}
    # ================================================================ 공시CE (한 표: 머리행 1개, 기간순 기초·변동·기말)
    w = W(sh['CE'], expect, plain=True)
    CEt = names['CE']
    MV = list(form['ce_rows'].items())
    CEL = form['ce_labels']
    if fixed:
        cols = [(c, lab) for c, lab in form['ce_cols']]
    else:
        cols = [(d, d) for d in dict.fromkeys(d for P in Ps for d in P['fs']['ce']['discs'])]
    owner = bool(CEL.get('owner'))
    nd = len(cols)
    c_own = 2 + nd if owner else None
    c_nci = 2 + nd + (1 if owner else 0)
    c_tot = c_nci + 1
    H = _disc_head(w, TT['CE'], Ps, meta, True, c_tot)
    r = H + 1
    hd = ['과목'] + [lab for _, lab in cols] + ([CEL['owner']] if owner else []) + [CEL['nci'], CEL['total']]
    for j, h in enumerate(hd, 1):
        w.put(r, j, h, hdr=True)
    hrow = r
    r += 1
    ce_close = {}
    re_d = acc[RE_]['disc']
    cls_of = (Ps[-1]['fs'].get('form') or {}).get('cls', {}) if fixed else {}
    col_discs = {c: ([d for d, g in cls_of.items() if g == c] if fixed else [c]) for c, _ in cols}
    div_par = [rr for rr, row in SR('SDV') if _s(row[1]) == meta['parent']]
    def cap_src_x(i, d):
        """자본 구성 공시계정 d 의 당기 변동(대변 +): 지배기업 열 + 종속기업 열 + 당기 조정분개."""
        pi, z = prev_fy(i), X('0', 0)
        parts = []
        for a_ in [a_ for a_ in meta['acc_order'] if acc[a_]['disc'] == d and acc[a_]['type'].startswith('자본') and a_ != NCI_]:
            now = bal_x(meta['parent'], a_, i)
            was = bal_x(meta['parent'], a_, pi) if pi is not None else cst_x(f'parent_eq|{a_}')
            parts += [was if was is not None else z, -now if now is not None else z]
            for s_ in Ps[i]['scope'][1:]:
                o_ = z if D_(co[s_]['acq']) >= D_(Ps[i]['fy_start']) else eq_was_x(i, s_, a_)
                n_ = eq_now_x(i, s_, a_)
                parts += [o_, -n_] if o_ is not None else [X('0', float('nan'))]
            parts.append(-aj_sumifs(i, dict(D=a_, S='<>개시')))
        return xsum([x_ for x_ in parts if x_.f not in ('0', '-0')] or [z])
    re_accts = [a_ for a_ in meta['acc_order'] if acc[a_]['disc'] == re_d and acc[a_]['type'].startswith('자본') and a_ != NCI_]
    for i, P in enumerate(Ps):
        ce = P['fs']['ce']
        if fixed:
            fv = P['fs']['form']['ce']
            opn = fv['open']
            mvv = lambda key, fv=fv: fv['mv'].get(key, {})
        else:
            opn = ce['open']
            mvv = lambda key, ce=ce: ce['mv'].get(key, {})
        rows_ = [('open', f'{P["fy_start"]}({pn[i]}초)', {c: opn.get(c, 0) for c, _ in cols}, ce['open_nci'], True)]
        for key, lab in MV:
            vals = mvv(key)
            nci_v = ce['mv'].get(key, {}).get('NCI', 0)
            if any(vals.get(c, 0) for c, _ in cols) or nci_v:
                rows_.append((key, lab, {c: vals.get(c, 0) for c, _ in cols}, nci_v, False))
        r0_ = r
        CEO[i] = r0_
        n_mv = len(rows_) - 1
        end_r = r + len(rows_)
        pi = prev_fy(i)
        for key, lab, vals, nci_v, is_open in rows_:
            w.put(r, 1, lab, bold=is_open, indent=0 if is_open else 1)
            for j, (c, _) in enumerate(cols):
                x = None
                if is_open:
                    if pi is not None:
                        x = ref(CEt, ce_close[pi], 2 + j, CEt)
                    elif ce.get('src') == '이월' and 'SOEQ' in IN:
                        rs_ = [rr for rr, row in SR('SOEQ') if _ival(row[0]) == i + 1 and _s(row[1]) in col_discs[c]]
                        x = xsum([ref(names['SOEQ'], rr, 3) for rr in rs_])
                    elif ce.get('src') == '이월' and i == 0 and any(k_.startswith('cons_eq|') for k_ in CSTR):
                        xs_ = [cst_x(f'cons_eq|{d}') for d in col_discs[c] if f'cons_eq|{d}' in CSTR]
                        x = xsum(xs_) if xs_ else X('0', 0)
                    elif ce.get('src') == '역산':
                        bref = bs_cells.get((('grp', c), i)) if fixed else bs_cells.get((c, i))
                        if bref and n_mv:
                            x = X(f'{BSN}!{bref}-SUM({CL(2 + j)}{r + 1}:{CL(2 + j)}{r + n_mv})',
                                  P['fs']['form']['ce']['close'].get(c, 0) - sum(vv[2].get(c, 0) for vv in rows_[1:]) if fixed
                                  else ce['close'].get(c, 0) - sum(vv[2].get(c, 0) for vv in rows_[1:]))
                        elif bref:
                            x = X(f'{BSN}!{bref}', vals[c])
                        elif n_mv and not (P['fs']['form']['ce']['close'] if fixed else ce['close']).get(c, 0):
                            # 기말 잔액이 0 이라 재무상태표 줄이 없는 자본 항목: 기초 = 0 - 변동
                            x = X(f'-SUM({CL(2 + j)}{r + 1}:{CL(2 + j)}{r + n_mv})', -sum(vv[2].get(c, 0) for vv in rows_[1:]))
                elif key == 'ni' and re_d in col_discs[c] and own_ni_x[i] is not None:
                    x = own_ni_x[i]
                elif key == 'oci':
                    xs = [ref(CIt, ci_disc_row[d], dc.d(i)) for d in col_discs[c] if d in ci_disc_row] \
                        + [ref(CIt, ci_rcy_row[d], dc.d(i)) for d in col_discs[c] if d in ci_rcy_row]
                    x = xsum(xs) if xs else None
                elif key == 'div_own' and re_d in col_discs[c] and div_par:
                    x = -xsum([ref(names['SDV'], rr, 4) for rr in div_par if _ival(IN['SDV'][rr - 3][0]) == i + 1])
                elif key in ('transfer', 'other'):
                    trs = [(s_, tr_tgt(i, s_)) for s_ in P['scope'][1:] if (P.get('info', {}).get(s_) or {}).get('dre')]
                    trs = [(s_, t_) for s_, t_ in trs if (t_ is not None) == (key == 'transfer')]
                    xs = [(own_tr_x(i, s_), t_ in col_discs[c]) for s_, t_ in trs if t_ in col_discs[c] or re_d in col_discs[c]]
                    if key == 'other' and re_d in col_discs[c]:
                        # 이익잉여금에 직접 넣은 당기 수기조정
                        xs += [(aj_sumifs(i, dict(D=a_, M='수기조정', S='<>개시')), True) for a_ in re_accts
                               if any(L_['e']['acct'] == a_ and L_['e']['kind'] == '수기조정' for L_ in LINES[i])]
                    caps_ = [d for d in col_discs[c] if d in (ce.get('capital_discs') or [])] if key == 'other' else []
                    rest_r = [q_ for q_ in range(r0_, end_r) if q_ != r]
                    col_v = {r0_ + n_: vv[2].get(c, 0) for n_, vv in enumerate(rows_)}
                    open_rev = pi is None and ce.get('src') == '역산'    # 기초가 이 열의 변동을 다시 참조한다
                    if caps_ and (open_rev or all(d in (ce.get('capital_checked') or []) for d in caps_)):
                        # 원천별 변동 합계에서 이 열의 다른 변동 줄을 뺀다(기말 잔액을 쓰지 않으므로 기말 차이 검증이 살아 있다)
                        oth_ = [X(f'{CL(2 + j)}{q_}', col_v[q_]) for q_ in rest_r if q_ != r0_ and col_v[q_]]
                        x_ = xsum([cap_src_x(i, d) for d in caps_])
                        xs.append((x_ - xsum(oth_) if oth_ else x_, False))
                    elif caps_:
                        # 원천 기초를 모르는 자본 구성: 기말 - 기초 - 다른 변동(엔진도 잔여로 계산)
                        bref = bs_cells.get((('grp', c), i)) if fixed else bs_cells.get((c, i))
                        seg_ = [(r0_, r - 1), (r + 1, end_r - 1)]
                        if bref:
                            f_ = ''.join(f'-SUM({CL(2 + j)}{p_}:{CL(2 + j)}{q_})' for p_, q_ in seg_ if p_ <= q_)
                            cl_ = P['fs']['form']['ce']['close'].get(c, 0) if fixed else ce['close'].get(c, 0)
                            xs = [(X(f'{BSN}!{bref}{f_}', cl_ - sum(col_v[q_] for q_ in rest_r)), False)]
                    pq = []
                    if re_d in col_discs[c]:
                        pq = [peq_x(i, None, key == 'transfer')]
                    elif key == 'transfer':
                        pq = [-y_ for y_ in (peq_x(i, d, True) for d in col_discs[c]) if y_ is not None]
                    xs += [(y_, False) for y_ in pq if y_ is not None and not caps_]
                    x = None if (not xs or any(x_ is None for x_, _ in xs)) else xsum([-x_ if ng else x_ for x_, ng in xs])
                    if not any(_ival(row[0]) == i + 1 for _, row in SR('SPEQ')) and not caps_ and vals[c]:
                        rd_ = re_direct_x(i)
                        x = pick(vals[c], x, [rd_, -rd_])
                elif key == 'eqtx':
                    accs = [a_ for a_ in meta['acc_order'] if acc[a_]['disc'] in col_discs[c] and acc[a_]['type'].startswith('자본')]
                    x = -xsum([aj_sumifs(i, dict(D=a_, M='지분변동', S='당기')) for a_ in accs])
                fput(w, r, 2 + j, x, vals[c], '첫 기간 개시: 자본변동표 기초' if (is_open and pi is None) else '미완 공시: 자본변동표 변동',
                     num=True)
            if owner:
                w.put(r, c_own, f'=SUM(B{r}:{CL(1 + nd)}{r})', num=True, val=sum(vals.values()))
            xn = None
            if is_open:
                if pi is not None:
                    xn = ref(CEt, ce_close[pi], c_nci, CEt)
                elif ce.get('src') == '이월' and 'SOEQ' in IN:
                    rs_ = [rr for rr, row in SR('SOEQ') if _ival(row[0]) == i + 1 and _s(row[1]) in ('비지배지분', NCI_)]
                    xn = xsum([ref(names['SOEQ'], rr, 3) for rr in rs_])
                elif ce.get('src') == '이월' and i == 0 and any(k_.startswith('cons_eq|') for k_ in CSTR):
                    xn = cst_x('cons_eq|비지배지분') or cst_x(f'cons_eq|{NCI_}') or X('0', 0)
                elif ce.get('src') == '역산' and ('NCI', i) in bs_cells and n_mv:
                    xn = X(f'{BSN}!{bs_cells[("NCI", i)]}-SUM({CL(c_nci)}{r + 1}:{CL(c_nci)}{r + n_mv})',
                           ce['close_nci'] - sum(vv[3] for vv in rows_[1:]))
            elif key == 'ni':
                xn = nci_ni_c[i]
            elif key == 'oci':
                xn = xsum([ref(CIt, rr_, dc.d(i)) for rr_ in nci_rows]) if nci_rows else None
            elif key == 'other':
                trs = [s_ for s_ in P['scope'][1:] if (P.get('info', {}).get(s_) or {}).get('dre') and tr_tgt(i, s_) is None]
                xn = -xsum([aj_sumifs(i, dict(O=s_, D=NCI_, Q='TR')) for s_ in trs]) if trs else None
            elif key in ('div_nci', 'acq', 'disp', 'eqtx'):
                cr = {'div_nci': dict(D=NCI_, Q='DIV'), 'acq': dict(D=NCI_, S='취득시점'), 'disp': dict(D=NCI_, Q='DISP'),
                      'eqtx': dict(D=NCI_, Q='EQTX')}[key]
                xn = -aj_sumifs(i, cr)
            fput(w, r, c_nci, xn, nci_v, '첫 기간 개시: 자본변동표 기초' if (is_open and pi is None) else '미완 공시: 자본변동표 변동', num=True)
            w.put(r, c_tot, f'=SUM(B{r}:{CL(1 + nd)}{r})+{CL(c_nci)}{r}', num=True, val=sum(vals.values()) + nci_v)
            r += 1
        w.put(r, 1, f'{P["date"]}({pn[i]}말)', bold=True)
        for j in range(2, c_tot + 1):
            w.put(r, j, f'=SUM({CL(j)}{r0_}:{CL(j)}{r - 1})', num=True, bold=True,
                  val=(sum(vv[2].get(cols[j - 2][0], 0) for vv in rows_) if j - 2 < nd else None))
        if True:
            for j, (c, _) in enumerate(cols):
                _BK.val[(CEt, f'{CL(2 + j)}{r}')] = sum(vv[2].get(c, 0) for vv in rows_)
            _BK.val[(CEt, f'{CL(c_nci)}{r}')] = sum(vv[3] for vv in rows_)
        _rule(w.ws, r, 1, c_tot, top=True, dbl=i == nP - 1)
        ce_close[i] = r
        r += 1
    r += 1
    for i in reversed(range(nP)):
        end = ce_close[i]
        w.put(r, 1, f'{pn[i]}말 차이')
        for j, (c, _) in enumerate(cols):
            ref_ = bs_cells.get((('grp', c), i)) if fixed else bs_cells.get((c, i))
            if ref_:
                w.put(r, 2 + j, f'={CL(2 + j)}{end}-{BSN}!{ref_}', num=True, fill=F_CHK, exp=0)
                CED[(i, c)] = CED[(i, _)] = (r, 2 + j)
                if len(col_discs[c]) == 1:
                    CED.setdefault((i, col_discs[c][0]), (r, 2 + j))
            CEC[c] = CEC[_] = 2 + j
            if len(col_discs[c]) == 1:
                CEC.setdefault(col_discs[c][0], 2 + j)
        CEC['NCI'] = CEC['비지배지분'] = c_nci
        if ('NCI', i) in bs_cells:
            w.put(r, c_nci, f'={CL(c_nci)}{end}-{BSN}!{bs_cells[("NCI", i)]}', num=True, fill=F_CHK, exp=0)
            CED[(i, 'NCI')] = CED[(i, '비지배지분')] = (r, c_nci)
        w.put(r, c_tot, f'={CL(c_tot)}{end}-{BSN}!{bs_cells[("자본총계", i)]}', num=True, fill=F_CHK, exp=0)
        r += 1
    refs['ce_tot'] = {i: (f'{q("CE")}!{CL(c_tot)}{ce_close[i]}') for i in range(nP)}
    need = max([_dw(c.value) + 2 * (c.alignment.indent or 0) for c in w.ws['A'][H:] if isinstance(c.value, str)] + [28])
    w.ws.column_dimensions['A'].width = min(need + 2, 60)
    for j in range(2, c_tot + 1):
        w.ws.column_dimensions[CL(j)].width = 18
    w.ws.freeze_panes = f'B{hrow + 1}'
    ptitle[w.ws.title] = (1, hrow)

    # ================================================================ 공시CF
    w = W(sh['CF'], expect, plain=True)
    H = _disc_head(w, TT['CF'], Ps, meta, True, dc.ncol, dc)
    on = [i for i, P in enumerate(Ps) if not P['cf'].get('omitted')]
    r = H + 1
    if not on:
        w.put(r, 1, '현금흐름 입력 없음(연결 현금흐름표 미작성)')
        for i in range(nP):
            w.put(r, dc.t(i), '현금흐름 입력 없음')
    BUCKET = {'조정': 'ADJ', '연결조정': 'ADJ', '자산부채변동': 'WC'}
    GLAB = {'ADJ': '조정', 'ADD': '현금의 유출이 없는 비용 등의 가산', 'SUB': '현금의 유입이 없는 수익 등의 차감',
            'WC': '영업활동으로 인한 자산부채의 변동'}

    def bkey(ln):
        if ln['act'] == '영업' and ln['grp'] in BUCKET:
            return (ln['act'], BUCKET[ln['grp']], ln['item'])
        if ln['act'] == '영업' and ln['grp'] == '당기순이익':
            return (ln['act'], 'NI', ln['item'])
        return (ln['act'], 'ITEM', ln['item'])
    bvals = {}
    bref = {}
    korder = []
    for i in on:
        for li, ln in enumerate(Ps[i]['cf']['lines']):
            k_ = bkey(ln)
            if k_ not in korder:
                korder.append(k_)
            bvals.setdefault(k_, {}).setdefault(i, []).append(ln['cons'])
            bref.setdefault(k_, {}).setdefault(i, []).append(ref(CFWt, CFL[(i, li)], 8 + len(Ps[i]['scope'])))
    korder = [k_ for k_ in korder if any(sum(v) for v in bvals[k_].values())]
    if fixed:
        def addsub(k_):
            t = acc.get(k_[2], {}).get('type')
            if t in ('수익', '비용'):
                return 'ADD' if t == '비용' else 'SUB'
            return 'ADD' if sum(sum(v) for v in bvals[k_].values()) >= 0 else 'SUB'
        remap = {k_: (k_[0], addsub(k_), k_[2]) for k_ in korder if k_[1] == 'ADJ'}
        bvals = {remap.get(k_, k_): v for k_, v in bvals.items()}
        bref = {remap.get(k_, k_): v for k_, v in bref.items()}
        korder = [remap.get(k_, k_) for k_ in korder]
    acts = [tuple(x) for x in form['cf']['acts']]
    act_rows = []
    CFA = {}
    GORD = ['NI', 'ADJ', 'ADD', 'SUB', 'WC', 'ITEM']

    def cfput(rr, col, k_, i):
        parts = bvals[k_].get(i, [])
        xs = bref[k_].get(i, [])
        fput(w, rr, col, xsum(xs) if xs else None, sum(parts), '미완 공시: 현금흐름표', num=True)
    for act, lab in (acts if on else []):
        ks = [k_ for k_ in korder if k_[0] == act]
        if act == '영업':
            ks = sorted(ks, key=lambda k_: GORD.index(k_[1]))
        w.put(r, 1, _lab(lab)[0], bold=True)
        ar = r
        r += 1
        tops = []
        no = 0
        done_b = set()
        for k_ in ks:
            b_ = k_[1]
            if b_ in ('ADJ', 'ADD', 'SUB', 'WC'):
                if b_ in done_b:
                    continue
                done_b.add(b_)
                no += 1
                gr = r
                w.put(r, 1, f'{no}. {GLAB[b_]}' if fixed else GLAB[b_], indent=1)
                r += 1
                s0 = r
                for k2 in [x for x in ks if x[1] == b_]:
                    w.put(r, 1, k2[2], indent=2)
                    for i in on:
                        cfput(r, dc.d(i), k2, i)
                    r += 1
                for i in on:
                    w.put(gr, dc.t(i), '=' + _sum(CL(dc.d(i)), s0, r - 1), num=True,
                          exp=sum(sum(bvals[k2].get(i, [])) for k2 in ks if k2[1] == b_))
                tops.append(gr)
            else:
                no += 1
                w.put(r, 1, f'{no}. {k_[2]}' if fixed else k_[2], indent=1)
                for i in on:
                    cfput(r, dc.t(i), k_, i)
                tops.append(r)
                r += 1
        for i in on:
            f_ = '+'.join(f'{CL(dc.t(i))}{x}' for x in tops) or '0'
            w.put(ar, dc.t(i), '=' + f_, num=True, bold=True, exp=Ps[i]['cf']['acts'].get(act, 0))
        act_rows.append(ar)
        CFA[act] = ar
    tail_rows = {}
    for key, lab in (form['cf']['tail'] if on else []):
        w.put(r, 1, _lab(lab)[0], bold=True)
        tail_rows[key] = r
        r += 1
    refs['cf_end'] = {}
    if on:
        net_r, op_r, fx_r, end_r = (tail_rows[x] for x in ('net', 'open', 'fx', 'close'))
        for i in on:
            P = Ps[i]
            c_ = CL(dc.t(i))
            nc = len(P['scope'])
            w.put(net_r, dc.t(i), '=' + '+'.join(f'{c_}{x}' for x in act_rows), num=True, bold=True, val=sum(P['cf']['acts'].values()))
            fput(w, op_r, dc.t(i), ref(CFWt, CFL[('open', i)], 8 + nc), P['cf']['opening'] + P['cf']['open_adj'], '미완 공시: 현금흐름표',
                 num=True, bold=True)
            fput(w, fx_r, dc.t(i), ref(CFWt, CFL[('fx', i)], 8 + nc), P['cf']['fx'], '미완 공시: 현금흐름표', num=True, bold=True)
            w.put(end_r, dc.t(i), f'={c_}{net_r}+{c_}{op_r}+{c_}{fx_r}', num=True, bold=True, exp=P['cf']['closing'])
            refs['cf_end'][i] = (f'{q("CF")}!{c_}{end_r}', P['cf']['closing'])
            outs['CF'].append((end_r, i, dc.t(i), ('disc', [meta['cash_disc']]), P['cf']['closing']))
        _rule(w.ws, net_r, 1, dc.ncol, top=True)
        _rule(w.ws, end_r, 1, dc.ncol, top=True, dbl=True)
        for i in range(nP):
            if i not in on:
                w.put(H + 1, dc.t(i), '현금흐름 입력 없음')
    _disc_widths(w, dc, H)
    ptitle[w.ws.title] = (1, H)
    wk_ref = lambda part, i, n: f"'{names[('WB' if part == 'BS' else 'WP', i)]}'!{CL(cms[i]['연결'])}{n['r']}"

    # 공시표 바깥 차이 열(인쇄 영역 밖): 공시 금액 - 정산표 연결 금액
    for part, sk in (('BS', 'BS'), ('PL', 'PL'), ('CF', 'CF')):
        ws = sh[sk]
        if not outs[part]:
            continue
        Hh = ptitle[ws.title][1]
        w = W(ws, expect, plain=True)
        for i in range(nP):
            w.put(Hh, dc.oc(i), '차이', hdr=True)
            ws.column_dimensions[CL(dc.oc(i))].width = 12
        ws.column_dimensions[CL(dc.ncol + 1)].width = 3
        for rr, i, col, k_, dval in outs[part]:
            wpart = 'PL' if part == 'PL' else 'BS'
            if k_[0] == 'disc':
                ns = [wk_disc[(wpart, d)] for d in k_[1] if (wpart, d) in wk_disc]
            elif k_[0] == 'top':
                ns = [L['tops'][k_[1]]]
            else:
                ns = [L['ni']]
            if not ns:
                continue
            wv = sum(VAL[i][id(n)]['연결'] for n in ns)
            f = f'={CL(col)}{rr}-' + '-'.join(wk_ref(wpart, i, n) for n in ns)
            w.put(rr, dc.oc(i), f, num=True, fill=F_CHK, exp=dval - wv)
        plast[ws.title] = dc.ncol

    # ================================================================ 5. 환산_working 환산차이 롤포워드 (지배 몫)
    w = W(sh['FX'], expect)
    r = fx_end
    for i, P in enumerate(Ps):
        if not P['cta_exp']:
            continue
        w.put(r, 1, f'{P["label"]} 해외사업환산손익(지배 몫) 재계산', bold=True)
        r += 1
        for j, h in enumerate(['종속기업', '종속 환산차이 지배 몫', '영업권 환산차이', 'FV차액 환산차이 지배 몫', '합계'], 1):
            w.put(r, j, h, hdr=True)
        r += 1
        s0 = r
        tot = 0
        for s, x in P['cta_exp'].items():
            w.put(r, 1, co[s]['name'])
            for j, key in ((2, 'sub'), (3, 'gw'), (4, 'fvd')):
                w.put(r, j, x[key], num=True, fill=F_CALC, cat='엔진 독립 재계산: 환산차이') if x[key] else w.put(r, j, None, num=True)
            w.put(r, 5, f'=SUM(B{r}:D{r})', num=True, val=x['sub'] + x['gw'] + x['fvd'])
            tot += x['sub'] + x['gw'] + x['fvd']
            r += 1
        ob = -sum(e['amt'] for e in P['entries'] if e['acct'] == CTA_ and e['kind'] == '외부차이이연법인세')
        w.put(r, 1, '외부차이 이연법인세 세효과(기타포괄손익)')
        fput(w, r, 5, -aj_sumifs(i, dict(D=CTA_, M='외부차이이연법인세')), ob, '엔진 독립 재계산: 환산차이', num=True, fill=F_CALC)
        r += 1
        w.put(r, 1, '재계산 합계', bold=True)
        w.put(r, 5, f'=SUM(E{s0}:E{r - 1})', num=True, bold=True, val=tot + ob)
        _rule(w.ws, r, 1, 5)
        refs['cta'][P['k']] = (f'{q("FX")}!E{r}', tot + ob)
        r += 1
        w.put(r, 1, '정산표 해외사업환산손익')
        n_ = acct_row.get(CTA_)
        fput(w, r, 5, (-wk_x('BS', i, n_) if n_['s'] > 0 else wk_x('BS', i, n_)) if n_ is not None else None,
             -P['cons'].get(CTA_, 0), '미완 working: 해외 환산', num=True, fill=F_CALC)
        r += 1
        w.put(r, 1, '차이')
        w.put(r, 5, f'=E{r - 1}-E{r - 2}', num=True, fill=F_CHK)
        r += 2

    # ================================================================ 검증
    w = W(sh['CHK'], expect)
    title_row(w, '검증')
    for j, h in enumerate(['항목', '정산표 값', '재계산 값', '차이'], 1):
        w.put(3, j, h, hdr=True)
    items = []
    for i in reversed(range(nP)):
        P = Ps[i]
        k = P['k']
        WB = f"'{names[('WB', i)]}'"
        WP = f"'{names[('WP', i)]}'"
        cc = CL(cms[i]['연결'])
        vv = VAL[i]
        cell = lambda sht, n, col=cc: f'{sht}!{col}{n["r"]}'
        tA, le = L['tops']['자산'], L['le']
        items.append((f'{pn[i]} 대차', cell(WB, tA), vv[id(tA)]['연결'], cell(WB, le), vv[id(le)]['연결']))
        dr = sum(e['amt'] for e in P['entries'] if e['amt'] > 0)
        cr = -sum(e['amt'] for e in P['entries'] if e['amt'] < 0)
        items.append((f'{pn[i]} 조정분개 대차', f'SUM({rng("E", i)})', dr, f'SUM({rng("F", i)})', cr))
        items.append((f'{pn[i]} 당기순이익', cell(WP, L['ni']), vv[id(L['ni'])]['연결'], pl_ni[i], P['fs']['ni']))
        n_ = acct_row.get(NCI_)
        if n_ is not None and k in refs['nci']:
            items.append((f'{pn[i]} 비지배지분', cell(WB, n_), vv[id(n_)]['연결'], refs['nci'][k][0], refs['nci'][k][1]))
        n_ = acct_row.get(A['GW'])
        if n_ is not None and k in refs['gw']:
            items.append((f'{pn[i]} 영업권', cell(WB, n_), vv[id(n_)]['연결'], '+'.join(refs['gw'][k][0]), refs['gw'][k][1]))
        if k in refs['dt']:
            na, nl = acct_row.get(A['DTA']), acct_row.get(A['DTL'])
            cj = CL(cms[i]['조정'])
            f1 = '+'.join(x for x in ((cell(WB, na, cj) if na else ''), (f'-{cell(WB, nl, cj)}' if nl else '')) if x) or '0'
            e1 = (vv[id(na)]['조정'] if na else 0) - (vv[id(nl)]['조정'] if nl else 0)
            items.append((f'{pn[i]} 이연법인세 조정', f1.replace('+-', '-'), e1, refs['dt'][k][0], refs['dt'][k][1]))
        n_ = acct_row.get(CTA_)
        if n_ is not None and k in refs['cta']:
            items.append((f'{pn[i]} 해외사업환산손익', cell(WB, n_), vv[id(n_)]['연결'], refs['cta'][k][0], refs['cta'][k][1]))
        n_ = wk_disc.get(('BS', meta['cash_disc']))
        if n_ is not None and i in refs['cf_end']:
            items.append((f'{pn[i]} 현금', cell(WB, n_), vv[id(n_)]['연결'], refs['cf_end'][i][0], refs['cf_end'][i][1]))
        tE = L['tops']['자본']
        items.append((f'{pn[i]} 자본총계', cell(WB, tE), vv[id(tE)]['연결'], refs['ce_tot'][i], P['fs']['bs_tot']['자본']))
    r = 5
    SUMR = {}
    for lab, f1, e1, f2, e2 in items:
        SUMR[lab] = (r, e1 - e2)
        w.put(r, 1, lab)
        w.put(r, 2, f'={f1}', num=True, fill=F_CALC, exp=e1)
        w.put(r, 3, f'={f2}', num=True, fill=F_CALC, exp=e2)
        w.put(r, 4, f'=B{r}-C{r}', num=True, fill=F_CHK, exp=e1 - e2)
        r += 1
    w.put(4, 1, '차이 합계', bold=True)
    w.put(4, 4, f'=SUMPRODUCT(ABS(D5:D{max(r - 1, 5)}))', num=True, fill=F_CHK, bold=True,
          exp=sum(abs(e1 - e2) for _, _, e1, _, e2 in items))
    _rule(w.ws, 4, 1, 4)
    r += 1
    n_by = {x: sum(1 for v in V['rows'] if v['result'] == x) for x in ('PASS', 'FAIL', 'REVIEW', 'INFO')}
    w.put(r, 1, '세부 검증', bold=True)
    w.put(r, 2, ', '.join(f'{k_} {v}' for k_, v in n_by.items() if v))
    r += 1
    d0 = r
    for j, h in enumerate(['코드 항목', '값', '판정', '비고'], 1):
        w.put(r, j, h, hdr=True)
    r += 1
    kix = {P['k']: i for i, P in enumerate(Ps)}
    src_last = max(BAL.values()) if BAL else 4
    srng = lambda col: f"'{SRCt}'!${col}$4:${col}${src_last}"

    def v_res(v):
        """세부 검증 값 중 통합문서 셀로 다시 계산되는 항목(대차, 상계 후 잔액, 기말현금 대사, 롤포워드)의 수식."""
        i = kix.get(v['k'])
        if i is None:
            return None
        P = Ps[i]
        nm = v['name']
        m_ = re.search(r' (\S+) 대차\((기능통화|표시통화)\)$', nm) if v['code'] == 'V02' else None
        if m_:
            c = m_.group(1)
            if m_.group(2) == '표시통화' and co.get(c, {}).get('foreign') and c != meta['parent']:
                fb = FXB.get((i, c))
                if not fb:
                    return None
                return xsum([ref(FXt, rr, 6) for rr in list(fb['rows'].values()) + TRC.get((i, c, CTA_), [])])
            xs = [bal_x(c, a, i) for a in meta['acc_order'] if (c, a, i) in BAL]
            if not xs:
                return None
            col = CL(5 + i)
            f = '+'.join(f'{"-" if SIGN[t] < 0 else ""}SUMIFS({srng(col)},{srng("A")},"{c}",{srng("D")},"{t}")' for t in SIGN)
            return X(f.replace('+-', '-'), xsum(xs).v)
        m_ = re.search(r'조정 블록 (\S+) (\S+) 대차$', nm) if v['code'] == 'V03' else None
        if m_:
            return aj_sumifs(i, dict(O=m_.group(1), S=m_.group(2)))
        if v['code'] == 'V05':
            m_ = re.search(r'투자주식\((.+)\) 상계 후 잔액$', nm)
            if m_ and m_.group(1) in acct_row:
                n_ = acct_row[m_.group(1)]
                x = wk_x('BS', i, n_)
                return x if n_['s'] > 0 else -x
            m_ = re.search(r' (\S+) 자본\(자본금 등\) 상계 후 잔액$', nm)
            if m_:
                s_ = m_.group(1)
                cap = [a for a in P['tr'][s_]['krw'] if acc.get(a, {}).get('type') == '자본-기타' and a != NCI_]
                parts = []
                for a in cap:
                    if co[s_].get('foreign') and s_ != meta['parent']:
                        rows_ = TRC.get((i, s_, a))
                        if not rows_:
                            return None
                        parts.append(xsum([ref(FXt, rr, 6) for rr in rows_]))
                    else:
                        if (s_, a, i) not in BAL:
                            return None
                        parts.append(bal_x(s_, a, i))
                    parts.append(aj_sumifs(i, dict(O=s_, D=a)))
                return xsum(parts) if parts else None
        m_ = re.search(r' (\S+) 현금흐름표 기말현금 대사\(기능통화\)$', nm) if v['code'] == 'V11' else None
        if m_:
            c = m_.group(1)
            rows_ = [ref(names['SCF'], rr, 6) for rr, row in CFS.get((c, i + 1), []) if _s(row[2]) in ('영업', '투자', '재무', '기초현금')]
            cash = [bal_x(c, a, i) for a in meta['acc_order'] if acc[a].get('disc') == cash_d and (c, a, i) in BAL]
            dd = D_(co[c].get('disp')) if c != meta['parent'] else None
            if dd and D_(P['fy_start']) <= dd <= D_(P['date']):
                cash = [cox(c, 14)] if cox(c, 14) is not None else None
                if cash is None:
                    return None
            if not rows_:
                return None
            return xsum(rows_) - (xsum(cash) if cash else X('0', 0))
        smap = [('V04', '공시 재무상태표 대차', '대차', 1), ('V13', '공시 손익계산서 당기순이익 = 연결 시산', '당기순이익', -1),
                ('V11', '연결 현금흐름표 기말현금 = 연결 재무상태표 현금', '현금', -1), ('V07', '비지배지분 롤포워드(', '비지배지분', -1),
                ('V10', '연결 이연법인세 = 회사별 + 연결조정 범주 합', '이연법인세 조정', 1)]
        for cd_, pat, key, sg in smap:
            if v['code'] == cd_ and pat in nm and f'{pn[i]} {key}' in SUMR:
                rr, vv = SUMR[f'{pn[i]} {key}']
                x = X(f'D{rr}', vv)
                return x if sg > 0 else -x
        if v['code'] == 'V13' and ('총포괄손익 = 당기순이익 + 기타포괄손익' in nm or nm.endswith('총포괄손익 귀속 합계')) and '양식]' not in nm:
            c_ = CL(dc.t(i))
            cr = lambda k_: f"'{CIt}'!{c_}{CIR[k_]}"
            ci = P['fs']['ci']
            if '귀속' in nm:
                return X(f"{cr('own')}+{cr('nci')}-{cr('tci')}", ci['own_tci'] + ci['nci_tci'] - ci['tci'])
            return X(f"{cr('tci')}-{cr('ni')}-{cr('oci')}", ci['tci'] - ci['ni'] - ci['oci_total'])
        if v['code'] == 'V09' and nm.endswith('환산차이 롤포워드(기초 + 당기 변동 = 기말)') and f'{pn[i]} 해외사업환산손익' in SUMR:
            rr, vv = SUMR[f'{pn[i]} 해외사업환산손익']
            return -X(f'D{rr}', vv)
        m_ = re.search(r'내부배당 제거 후 (.+) 연결 잔액 차변 아님', nm) if v['code'] == 'V31' else None
        if m_ and m_.group(1) in acct_row:
            n_ = acct_row[m_.group(1)]
            x = wk_x('PL', i, n_)
            return x if n_['s'] > 0 else -x
        m_ = re.search(r' (\S+) 단계취득 (상계 투자주식 = 이전 보유지분 공정가치 \+ 추가 대가|투자주식 조정 = )', nm) if v['code'] == 'V05' else None
        if m_ and m_.group(1) in co:
            s_ = m_.group(1)
            rr = next((q_ for q_, row in EVR.get(s_, []) if _s(row[2]) == '단계취득'), None)
            if rr is None or cox(s_, 9) is None:
                return None
            inv = co[s_]['inv_acct']
            fvc = ref(names['SEV'], rr, 15) + ref(names['SEV'], rr, 6)
            if m_.group(2).startswith('상계'):
                x = -aj_sumifs(i, dict(O=s_, M='투자자본상계', D=inv)) - fvc
            else:
                x = aj_sumifs(i, dict(O=s_, M='단계취득', D=inv)) - (fvc - cox(s_, 9))
            return X(x.f, v['value'])
        if v['code'] == 'V06' and nm.endswith('내부거래 상계 분개 차대 합계'):
            return aj_sumifs(i, dict(M='내부거래'))
        if v['code'] == 'V08' and nm.endswith('연결순이익 = 회사별 순이익 합 - 조정 손익'):
            cs = [pl_ni_cell[(i, c)] for c in P['scope'] if (i, c) in pl_ni_cell]
            return wk_x('PL', i, L['ni']) - xsum(cs) + aj_sumifs(i, dict(A='PL'))
        if v['code'] == 'V04' and nm.endswith('연결 시산 대차'):
            lv = [n for part in ('BS', 'PL') for n in L[part] if n is not None and n['kind'] == 'leaf']
            xs = [(wk_x(part, i, n) if n['s'] > 0 else -wk_x(part, i, n)) for part in ('BS', 'PL') for n in L[part]
                  if n is not None and n['kind'] == 'leaf']
            return xsum(xs) if lv else None
        if v['code'] == 'V08' and nm.endswith('지배 귀속 + 비지배 귀속 = 연결순이익'):
            if own_ni_x.get(i) is None or nci_ni_c.get(i) is None:
                return None
            return own_ni_x[i] + nci_ni_c[i] - X(pl_ni[i], P['fs']['ni'])
        if v['code'] == 'V11' and nm.endswith('현금흐름표 당기순이익 = 연결 당기순이익') and not P['cf'].get('omitted'):
            li = next((n for n, ln in enumerate(P['cf']['lines']) if ln['item'] == P['cf']['ni_line'] and ln['act'] == '영업'), None)
            if li is None or (i, li) not in CFL:
                return None
            return ref(CFWt, CFL[(i, li)], 8 + len(P['scope'])) - X(pl_ni[i], P['fs']['ni'])
        m_ = re.search(r'자본변동표 (\S+) (?:기초 \+ 변동 - 기말|기말 = 재무상태표)$', nm) if v['code'] == 'V12' and '양식]' not in nm else None
        if m_ and (i, m_.group(1)) in CED:
            rr, cc_ = CED[(i, m_.group(1))]
            return ref(CEt, rr, cc_)
        m_ = re.search(r'기초 (\S+) = 전기말$', nm) if v['code'] == 'V14' else None
        if m_:
            pi = prev_fy(i)
            if pi is None:
                return None
            if m_.group(1) == '현금':
                if ('open', i) not in CFL or pi not in refs.get('cf_end', {}):
                    return None
                return ref(CFWt, CFL[('open', i)], 8 + len(P['scope'])) - X(refs['cf_end'][pi][0], refs['cf_end'][pi][1])
            cc_ = CEC.get(m_.group(1))
            if cc_ is None or i not in CEO or pi not in ce_close:
                return None
            return ref(CEt, CEO[i], cc_) - ref(CEt, ce_close[pi], cc_)
        if v['code'] == 'V28' and i in CFR:
            g = CFR[i]
            nc, s0, fr = g['nc'], g['s0'], g['fr']
            cv_ = lambda col, row: ref(CFWt, row, col)
            if nm.endswith('합산 + 제거 + 손익조정 + 연결범위 = 연결'):
                if fr <= s0:
                    return None
                rg = lambda col: f'{CL(col)}{s0}:{CL(col)}{fr - 1}'
                co_sum = '+'.join(rg(4 + j) for j in range(nc))
                f = (f"SUMPRODUCT(--((ABS({co_sum}-{rg(4 + nc)})>=0.5)+(ABS({rg(4 + nc)}+{rg(5 + nc)}+{rg(6 + nc)}+{rg(7 + nc)}-{rg(8 + nc)})>=0.5)>0))")
                gv = lambda col, row: _BK.val.get((CFWt, f'{CL(col)}{row}'), 0) or 0
                bad = sum(1 for row in range(s0, fr) if abs(sum(gv(4 + j, row) for j in range(nc)) - gv(4 + nc, row)) >= 0.5
                          or abs(sum(gv(c_, row) for c_ in range(4 + nc, 8 + nc)) - gv(8 + nc, row)) >= 0.5)
                return X(re.sub(r'([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)', lambda m2: f"'{CFWt}'!{m2.group(1)}", f), bad)
            cf = P['cf']
            cc_ = CL(8 + nc)
            m_ = re.search(r'현금흐름 (\S+)활동 줄 합 = 활동 합계$', nm)
            if m_ and m_.group(1) in CFA:
                a_ = m_.group(1)
                lis = [n for n, ln in enumerate(cf['lines']) if ln['act'] == a_ and (i, n) in CFL]
                f = '+'.join(f"'{CFWt}'!{cc_}{CFL[(i, n)]}" for n in lis) or '0'
                return X(f"{f}-'{names['CF']}'!{CL(dc.t(i))}{CFA[a_]}", sum(ln['cons'] for ln in cf['lines'] if ln['act'] == a_) - cf['acts'][a_])
            if nm.endswith('현금흐름 줄 합 = 현금 순증감') and fr > s0:
                return X(f"SUM('{CFWt}'!{cc_}{s0}:{cc_}{fr - 1})-'{CFWt}'!{cc_}{fr}", sum(ln['cons'] for ln in cf['lines']) - cf['flows'])
            if nm.endswith('기초현금 + 기초조정 + 순증감 + 환율변동효과 = 기말현금'):
                return X(f"'{CFWt}'!{cc_}{fr}+'{CFWt}'!{cc_}{g['o']}+'{CFWt}'!{cc_}{g['x']}-'{CFWt}'!{cc_}{g['c']}",
                         cf['opening'] + cf['open_adj'] + cf['flows'] + cf['fx'] - cf['closing'])
        BSt = names['BS']
        if v['code'] == 'V27' and nm.endswith('공시 손익 줄 합 = 당기순이익'):
            from consol_fs import PL_EXPENSE
            clsd = {x['disc']: x['cls'] for x in P['fs']['pl']}
            PLt_ = names['PL']
            parts, nir = [], None
            for rr, ii, col, kk, dv in outs['PL']:
                if ii != i:
                    continue
                if kk[0] == 'ni':
                    nir = (rr, col)
                elif kk[0] == 'disc':
                    sg = '-' if clsd.get(kk[1][0]) in PL_EXPENSE else '+'
                    parts.append(f"{sg}'{PLt_}'!{CL(col)}{rr}")
            if nir is None or not parts:
                return None
            return X(f"0{''.join(parts)}-'{PLt_}'!{CL(nir[1])}{nir[0]}", v['value'])
        m_ = re.search(r'공시 재무상태표 (자산|부채|자본) 줄 합 = ', nm) if v['code'] == 'V27' else None
        if m_ and (f'{m_.group(1)}총계', i) in bs_cells and not fixed:
            secs = ('자산', '부채', '자본')
            trow = lambda sec: int(re.sub(r'^[A-Z]+', '', bs_cells[(f'{sec}총계', i)]))
            k_ = secs.index(m_.group(1))
            lo = trow(secs[k_ - 1]) if k_ > 0 else 0
            hi = trow(secs[k_])
            ln_ = [ref(BSt, rr, col) for rr, ii, col, kk, dv in outs['BS'] if ii == i and kk[0] == 'disc' and lo < rr < hi]
            tc = bs_cells[(f'{m_.group(1)}총계', i)]
            return xsum(ln_) - ref(BSt, int(re.sub(r'^[A-Z]+', '', tc)), openpyxl.utils.column_index_from_string(re.sub(r'\d+$', '', tc)))
        m_ = re.search(r' (\S+) (\d{4}-\d{2}-\d{2}) 자본거래 차액 배분 합계 = 차액$', nm) if v['code'] == 'V18' else None
        if m_:
            lns = [Ln for Ln in LINES[i] if Ln['e']['blk'] == m_.group(1) and Ln['e']['kind'] == '지분변동'
                   and f'({m_.group(2)})' in (Ln['e']['memo'] or '')]
            if not lns:
                return None
            return X('+'.join(f"'{AJt}'!E{Ln['r']}-'{AJt}'!F{Ln['r']}" for Ln in lns), sum(Ln['e']['amt'] for Ln in lns))
        m_ = re.search(r'자본거래 차액\((.+)\) (기초 누계 \+ 당기 이벤트 - 기말 누계|기말 누계 = 연결조정 잔액|기초 누계 = 전기말)', nm) if v['code'] == 'V18' else None
        if m_ and m_.group(1) in acct_row:
            a_ = m_.group(1)
            n_ = acct_row[a_]
            wcr = lambda k_: (-wk_x('BS', k_, n_) if n_['s'] > 0 else wk_x('BS', k_, n_))      # 기말 누계(대변 +)
            if m_.group(2).startswith('기초 누계 = '):
                pi = prev_fy(i)
                return (-aj_sumifs(i, dict(D=a_, S='개시')) - wcr(pi)) if pi is not None else None
            if m_.group(2).startswith('기말'):
                return -aj_sumifs(i, dict(D=a_, M='지분변동')) - aj_sumifs(i, dict(D=a_, S='개시', M='<>지분변동')) - wcr(i)
            pi = prev_fy(i)
            opn = wcr(pi) if pi is not None else -aj_sumifs(i, dict(D=a_, S='개시'))
            return opn - aj_sumifs(i, dict(D=a_, M='지분변동', S='당기')) - wcr(i)
        m_ = re.search(r'지배기업 지분거래 줄 (.+) 지배기업 금액 재분류 후 0$', nm) if v['code'] == 'V20' else None
        if m_ and i in CFR:
            nc = CFR[i]['nc']
            lis = [n for n, ln in enumerate(P['cf']['lines']) if ln['item'] == m_.group(1) and (i, n) in CFL]
            if not lis:
                return None
            return xsum([ref(CFWt, CFL[(i, n)], 4) + ref(CFWt, CFL[(i, n)], 7 + nc) for n in lis])
        m_ = re.search(r'공시 재무상태표 (자산|부채|자본) 줄 합 = ', nm) if v['code'] == 'V27' else None
        if m_ and fixed:
            ws_ = wb[BSt]
            tr_ = {}
            for rr in range(1, ws_.max_row + 1):
                t_ = re.sub(r'^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ\d.()\s]+', '', str(ws_.cell(rr, 1).value or '')).replace(' ', '')
                if t_ in ('자산총계', '부채총계', '자본총계') and t_ not in tr_:
                    tr_[t_] = rr
            secs = ('자산', '부채', '자본')
            k_ = secs.index(m_.group(1))
            if any(f'{x_}총계' not in tr_ for x_ in secs[:k_ + 1]):
                return None
            lo = tr_[f'{secs[k_ - 1]}총계'] if k_ > 0 else 0
            hi = tr_[f'{secs[k_]}총계']
            ln_ = [ref(BSt, rr, col) for rr, ii, col, kk, dv in outs['BS'] if ii == i and kk[0] == 'disc' and lo < rr < hi]
            if m_.group(1) == '자본' and ('NCI', i) in bs_cells and not any(
                    rr == int(re.sub(r'^[A-Z]+', '', bs_cells[('NCI', i)])) for rr, ii, col, kk, dv in outs['BS'] if ii == i and kk[0] == 'disc'):
                nr_ = bs_cells[('NCI', i)]
                ln_.append(ref(BSt, int(re.sub(r'^[A-Z]+', '', nr_)), openpyxl.utils.column_index_from_string(re.sub(r'\d+$', '', nr_))))
            if not ln_:
                return None
            return xsum(ln_) - ref(BSt, hi, dc.t(i))
        m_ = re.search(r' (\S+) 영업권 롤포워드\(', nm) if v['code'] == 'V17' else None
        if m_ and (i, m_.group(1)) in GWR:
            rr, cc_ = GWR[(i, m_.group(1))]
            return ref(PPAt, rr, cc_) - aj_sumifs(i, dict(D=A['GW'], O=m_.group(1)))
        return None
    # 엔진 독립 재계산: 검증 프로그램이 엔진과 따로 푼 값(소유 행렬, 다단계 귀속, 지분율 사슬, 환산·상각·내부거래 독립 재계산)과 입력 폴더 대사(V32~V35)
    INDEP = ('V19', 'V22', 'V23', 'V24', 'V26', 'V29', 'V30', 'V32', 'V33', 'V34', 'V35', 'V44')

    def v_cat(v):
        nm = v['name']
        if (v['code'] in INDEP or '독립 재계산' in nm or '재계산 = 엔진' in nm or re.search(r'\[[^\]]*양식\]', nm)
                or nm.endswith('비지배순이익 = 비지배율 x 조정 후 종속기업 순이익')):
            return '엔진 독립 재계산: 세부 검증 값'
        return '엔진 독립 재계산: 검증 기록(건수·검토 메모 금액)'
    for v in V['rows']:
        w.put(r, 1, f"{v['code']} {_plain_text(v['name'])}")
        isn = isinstance(v['value'], (int, float)) and not isinstance(v['value'], bool)
        vx = v_res(v) if isn else None
        if vx is not None and vx.v == vx.v and abs(vx.v - v['value']) <= 0.005:
            w.put(r, 2, '=' + vx.f, num=True, exp=v['value'])
        else:
            if _DBG and _DBG in '세부 검증' and isn and vx is not None:
                print('[DBG] 세부', v['code'], v['name'][:60], v['value'], vx.v, vx.f[:600])
            w.put(r, 2, v['value'] if isn else str(v['value']), num=isn, cat=v_cat(v) if isn else None)
        w.put(r, 3, v['result'], fill=LEVEL_FILL.get(v['result']), align='center',
              color='FFFFFFFF' if v['result'] == 'FAIL' else None, bold=v['result'] == 'FAIL')
        w.put(r, 4, _plain_text(v['note']))
        r += 1
    if r - 1 >= d0:
        w.ws.row_dimensions.group(d0, r - 1, hidden=not n_by['FAIL'], outline_level=1)
        w.ws.sheet_properties.outlinePr.summaryBelow = False
    w.widths({'A': 40, 'B': 18, 'C': 18, 'D': 18})
    w.ws.freeze_panes = 'A4'
    ptitle[w.ws.title] = (3, 3)

    def oc_cands(i, x):
        """개시 확인 금액(엔진이 쓴 값)을 잇는 작업 셀 후보."""
        m_ = re.search(r'\((\S+)\)$', x['co'] or '')
        s_ = m_.group(1) if m_ else None
        it = x['item']
        out = []
        if s_ is None or s_ not in co:
            return out
        if it.startswith('취득일 영업권') and s_ in ACQ:
            out.append(ref(PPAt, ACQ[s_]['nci'] + 1, 3))
        elif it == '취득일 공정가치 차액' and s_ in ACQ:
            out += [ref(PPAt, ACQ[s_]['rate'] + 1, 2), ref(PPAt, ACQ[s_]['rate'] + 1, 3)]
        elif it.startswith('기초 환율'):
            out.append(rate_x(i, s_, 'ro'))
        elif it.startswith('개시 해외사업환산손익'):
            cx = cta_open_x(i, s_)
            if cx is not None:
                out += [cx, -cx]
        elif it.startswith('영업권 누적 상각'):
            out.append(-aj_sumifs(i, dict(O=s_, M='영업권상각', S='개시', D=A['GW'])))
        elif it.endswith(' 역사적 환산'):
            a_ = it[:-len(' 역사적 환산')]
            rr = (FXB.get((i, s_)) or {}).get('rows', {}).get(a_)
            if rr is not None:
                h = ref(FXt, rr, 8)
                base = (saq_x(s_, a_) * ref(PPAt, ACQ[s_]['rate'], 4)).rnd() if s_ in ACQ else None
                out += [h, -h]
                if base is not None:
                    out += [h - base, -(h - base), h + base, -(h + base)]
        return out

    # ================================================================ 개시 확인(이월 자료 없이 재구성한 기간의 가정 모음)
    if any(P.get('open_chk') for P in Ps):
        ws_oc = wb.create_sheet(f'개시 확인 {sfx}', index=wb.sheetnames.index(names['CHK']) + 1)
        w = W(ws_oc, expect)
        title_row(w, '확인 부탁드릴 개시 항목')
        r = 4
        for P in Ps:
            oc = P.get('open_chk') or []
            if not oc:
                continue
            w.put(r, 1, P['label'], bold=True)
            r += 1
            for j, h in enumerate(['회사', '항목', '엔진이 쓴 값', '근거', '회계사 확인'], 1):
                w.put(r, j, h, hdr=True)
            r += 1
            i = Ps.index(P)
            for x in oc:
                w.put(r, 1, x['co'])
                w.put(r, 2, x['item'])
                cands = oc_cands(i, x) if x['unit'] in ('amt', 'rate') else []
                hit = next((c_ for c_ in cands if c_ is not None and c_.v == c_.v and abs(c_.v - x['value']) <= (0.5 if x['unit'] == 'amt' else 1e-9)), None)
                if hit is not None:
                    w.put(r, 3, '=' + hit.f, num=x['unit'] == 'amt', rate=x['unit'] == 'rate', fill=F_CALC, exp=x['value'])
                elif x['unit'] == 'amt':
                    w.put(r, 3, x['value'], num=True, fill=F_KEY, exp=x['value'], cat='가정 칸: 개시 확인')
                elif x['unit'] == 'rate':
                    w.put(r, 3, x['value'], rate=True, fill=F_KEY, cat='가정 칸: 개시 확인')
                else:
                    w.put(r, 3, x['value'], fill=F_KEY)
                w.put(r, 4, x['basis'], wrap=True)
                w.put(r, 5, x['ask'], wrap=True)
                r += 1
            r += 1
        w.widths({'A': 22, 'B': 30, 'C': 18, 'D': 60, 'E': 60})
        ws_oc.freeze_panes = 'A4'

    # ================================================================ 재요청 목록
    if 'REQ' in sh:
        w = W(sh['REQ'], expect)
        title_row(w, '재요청 목록')
        for j, h in enumerate(['No.', '자료', '사유'], 1):
            w.put(3, j, h, hdr=True)
        for i, (a, b) in enumerate(R['requests'], 1):
            w.put(3 + i, 1, '=ROW()-3', val=i)
            w.put(3 + i, 2, a, fill=F_KEY)
            w.put(3 + i, 3, b)
        r = 5 + len(R['requests'])
        w.put(r, 1, '가정 내역', bold=True)
        r += 1
        for j, h in enumerate(['구분', '대상', '내용', '가정값'], 1):
            w.put(r, j, h, hdr=True)
        for i, a in enumerate(R['assumptions'], 1):
            for j, v in enumerate(a, 1):
                w.put(r + i, j, v if not isinstance(v, float) else round(v, 4), fill=F_KEY if j == 4 else None, cat='가정 칸: 가정값')
        w.widths({'A': 14, 'B': 50, 'C': 60, 'D': 18})

    # ---------------------------------------------------------------- 마무리
    exp_at = {(sh_, cc_): v for sh_, cc_, v in expect}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and (c.font is None or c.font.name != FONT):
                    c.font = Font(name=FONT, size=11)
                v = c.value
                if isinstance(v, (int, float)) and not isinstance(v, bool) and c.number_format == 'General':
                    c.number_format = NUM if (isinstance(v, int) or float(v).is_integer() or abs(v) >= 1) else RATE
                elif hasattr(v, 'year') and c.number_format == 'General':
                    c.number_format = 'yyyy-mm-dd'
                if isinstance(v, (int, float)) and not isinstance(v, bool) and ws.title not in _BK.src:
                    _BK.cat.setdefault((ws.title, c.coordinate), '미분류')
        _fit_amount_widths(ws, {**_BK.val, **exp_at})
        _fit_header_widths(ws)
    for ws in wb.worksheets:
        _print_setup(ws, ptitle.get(ws.title), plast.get(ws.title))
    wb.calculation.fullCalcOnLoad = True
    p = wb.properties
    p.creator = ''
    p.lastModifiedBy = ''
    p.title = p.subject = p.description = p.keywords = p.category = None
    wb.save(out_path)
    strip_app_props(out_path)
    if expect_out:
        import os
        with open(expect_out, 'w', encoding='utf-8') as fh:
            json.dump(expect, fh, ensure_ascii=False)
        live = {k_: c_ for k_, c_ in _BK.cat.items()}
        with open(os.path.join(os.path.dirname(os.path.abspath(expect_out)), 'render_const.json'), 'w', encoding='utf-8') as fh:
            json.dump(dict(source=sorted(_BK.src), cells=[[a, b, c_] for (a, b), c_ in live.items()],
                           tried={k_: v for k_, v in _BK.tried.items()}), fh, ensure_ascii=False)
    return expect


def _wk_sheet(w, ttl, part, L, P, i, Ps, cms, VAL, names, co, rng, pl_ni, co_cell):
    """기간 하나의 연결정산표 시트(재무상태표 또는 손익계산서). 회사 열 = 원천 참조 수식, 조정 열 = 조정분개 SUMIFS."""
    ws = w.ws
    cm = cms[i]
    vv = VAL[i]
    pv = VAL[i - 1] if i > 0 else None
    prev = f"'{names[('WB' if part == 'BS' else 'WP', i - 1)]}'" if i > 0 else None
    plq = f"'{names[('WP', i)]}'"
    rows = L[part]
    last = cm['last']
    w.put(1, 1, ttl, bold=True)
    w.put(2, 1, f'{P["date"]} 현재' if part == 'BS' else f'{P["fy_start"]}부터 {P["date"]}까지')
    w.put(2, last, '(단위: 원)', align='right')
    for c in range(1, last + 1):
        w.put(4, c, None, hdr=True)
    low = {1: '과목', 2: '계정과목', cm['합산']: '단순합산', cm['조정']: '조정 계', cm['연결']: '연결'}
    for s in P['scope']:
        low[cm[s]] = co[s]['name']
    for t in ADJ_TYPES:
        w.put(4, cm[('차', t)], t, hdr=True)
        ws.merge_cells(start_row=4, start_column=cm[('차', t)], end_row=4, end_column=cm[('대', t)])
        low[cm[('차', t)]], low[cm[('대', t)]] = '차변', '대변'
    if '전기' in cm:
        low[cm['전기']], low[cm['증감']] = '전기 연결', '증감'
    for c in range(1, last + 1):
        w.put(5, c, low.get(c), hdr=True)
    comp = [cm[s] for s in P['scope']]
    num_keys = ['합산'] + [(x, t) for t in ADJ_TYPES for x in ('차', '대')] + ['조정', '연결']
    nkeys = [s for s in P['scope']] + num_keys + (['전기'] if prev else [])
    tE = L['tops']
    cval = {}               # (행, 회사) -> 값 (회사 열 그룹 합계 값 등록용)

    def cv(n, c):
        if n['kind'] == 'leaf':
            return n['s'] * P['tr'][c]['krw'].get(n['acct'], 0)
        if n['kind'] == 'grp':
            return sum(cv(k, c) for k in n['kids'])
        if n['kind'] in ('ni', 'pni'):
            return P['tr'][c]['ni']
        return 0
    for n in rows:
        if n is None:
            continue
        r = n['r']
        k = n['kind']
        is_grp = k in ('grp', 'pni', 'le')
        if k == 'leaf' and not n.get('shown'):
            w.put(r, 2, n['acct'])
        elif k == 'leaf':
            w.put(r, 1, n['label'], indent=n['lvl'])
            w.put(r, 2, n['acct'])
        elif k == 'ni':
            w.put(r, 2, n['label'])
        elif k == 'chk':
            w.put(r, 1, n['label'])
        else:
            w.put(r, 1, n['label'], bold=True, indent=n.get('lvl', 0))
        fill = F_CALC if k in ('leaf', 'ni') else None
        ex = vv.get(id(n), {})

        def put(key, f, e=None, val=None):
            w.put(r, cm[key], f, num=True, fill=fill, bold=is_grp, exp=e, val=val)
        if k == 'leaf':
            a, s = n['acct'], n['s']
            for c in P['scope']:
                x, v = co_cell(i, c, n)
                fput(w, r, cm[c], x, v, '미완 working: 정산표 회사 열', num=True, fill=F_CALC)
            put('합산', f'=SUM({CL(comp[0])}{r}:{CL(comp[-1])}{r})', ex['합산'])
            for t in ADJ_TYPES:
                for x, col in (('차', 'E'), ('대', 'F')):
                    put((x, t), f'=SUMIFS({rng(col, i)},{rng("D", i)},$B{r},{rng("H", i)},"{t}")', ex[(x, t)])
            dr = '+'.join(f'{CL(cm[("차", t)])}{r}' for t in ADJ_TYPES)
            cr = '+'.join(f'{CL(cm[("대", t)])}{r}' for t in ADJ_TYPES)
            put('조정', f'={dr}-({cr})' if s > 0 else f'={cr}-({dr})', ex['조정'])
            put('연결', f'={CL(cm["합산"])}{r}+{CL(cm["조정"])}{r}', ex['연결'])
            if prev:
                put('전기', f'={prev}!{CL(cms[i - 1]["연결"])}{r}', pv[id(n)]['연결'])
        elif k == 'grp':
            kids = [c['r'] for c in n['kids']]
            for key in nkeys:
                col = CL(cm[key])
                put(key, '=' + _plus(col, kids), ex.get(key) if key in num_keys else (pv[id(n)]['연결'] if key == '전기' else None),
                    val=cv(n, key) if key in P['scope'] else None)
        elif k == 'pni':
            inc = [c['r'] for c in L['tops_pl'] if c['s'] < 0]
            exp_ = [c['r'] for c in L['tops_pl'] if c['s'] > 0]
            for key in nkeys:
                col = CL(cm[key])
                if isinstance(key, tuple):
                    f = '=' + _plus(col, [c['r'] for c in L['tops_pl']])
                else:
                    f = '=' + _plus(col, inc) + ('-(' + _plus(col, exp_) + ')' if exp_ else '')
                put(key, f, ex.get(key) if key in num_keys else (pv[id(n)]['연결'] if key == '전기' else None),
                    val=P['tr'][key]['ni'] if key in P['scope'] else None)
        elif k == 'ni':
            for key in nkeys:
                col = CL(cm[key])
                put(key, f'={plq}!{col}{L["ni"]["r"]}', ex.get(key) if key in num_keys else (pv[id(n)]['연결'] if key == '전기' else None))
        elif k == 'le':
            for key in nkeys:
                col = CL(cm[key])
                put(key, f'={col}{tE["부채"]["r"]}+{col}{tE["자본"]["r"]}',
                    ex.get(key) if key in num_keys else (pv[id(n)]['연결'] if key == '전기' else None))
        elif k == 'chk':
            if part == 'BS':
                for key in [s for s in P['scope']] + ['합산', '조정', '연결'] + (['전기', '증감'] if prev else []):
                    col = CL(cm[key])
                    e = None if key in P['scope'] else 0
                    w.put(r, cm[key], f'={col}{tE["자산"]["r"]}-{col}{L["le"]["r"]}', num=True, fill=F_CHK, exp=e)
            continue
        if prev and k != 'chk':
            put('증감', f'={CL(cm["연결"])}{r}-{CL(cm["전기"])}{r}', ex['연결'] - pv[id(n)]['연결'])
        if k in ('grp', 'pni', 'le') and n.get('lvl', 0) == 0:
            _rule(ws, r, 1, last, top=True, dbl=n['label'] in ('자산총계', '부채와자본총계') or k == 'pni')
    need_a = [16] + [_dw(c.value) + 2 * (c.alignment.indent or 0) + 2 for c in ws['A'][5:] if isinstance(c.value, str)]
    need_b = [12] + [_dw(c.value) + 2 for c in ws['B'][5:] if isinstance(c.value, str)]
    ws.column_dimensions['A'].width = min(max(need_a), 40)
    ws.column_dimensions['B'].width = min(max(need_b), 32)
    for c in range(3, last + 1):
        ws.column_dimensions[CL(c)].width = 15 if c in comp else 17
    ws.column_dimensions.group(CL(comp[0]), CL(comp[-1]), hidden=True, outline_level=1)
    ws.column_dimensions.group(CL(cm[('차', ADJ_TYPES[0])]), CL(cm[('대', ADJ_TYPES[-1])]), hidden=False, outline_level=1)
    ws.freeze_panes = 'C6'


def _amt_len(x):
    """금액 서식(#,##0;(#,##0)) 표시 길이: 천 단위 쉼표, 음수 괄호."""
    return len(f'{abs(round(x)):,}') + (2 if x < 0 else 0)


def _fit_amount_widths(ws, exp_at):
    """금액 열 너비를 값 길이에 맞춘다(#### 방지). 값 셀은 그 값, 수식 셀은 렌더 기대값(있으면),
    기대값 없는 수식(합계 등)이 있는 열은 그 열 값 절대값 합(최대 100배) 크기로 본다. 줄이지는 않는다."""
    cols = {}
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if v is None or isinstance(v, bool):
                continue
            d = cols.setdefault(c.column_letter, dict(mx=0, tot=0, open_f=False))
            if isinstance(v, (int, float)):
                if '0.0' in c.number_format or '%' in c.number_format:
                    d['mx'] = max(d['mx'], len(f'{v:,.4f}'))
                    continue
                d['mx'] = max(d['mx'], _amt_len(v))
                d['tot'] += abs(v)
                d['big'] = max(d.get('big', 0), abs(v))
            elif isinstance(v, str) and v.startswith('='):
                e = exp_at.get((ws.title, c.coordinate))
                if isinstance(e, (int, float)):
                    d['mx'] = max(d['mx'], _amt_len(e))
                    d['big'] = max(d.get('big', 0), abs(e))
                elif c.number_format in (NUM,):
                    d['open_f'] = True
    for col, d in cols.items():
        need = d['mx']
        if d['open_f'] and d.get('big'):
            need = max(need, _amt_len(min(d['tot'] + d['big'], d['big'] * 100)) + 2)
        if not need:
            continue
        cur = ws.column_dimensions[col].width or 8.43
        if need + 1 > cur:
            ws.column_dimensions[col].width = need + 2


APP_XML = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
           'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application></Application></Properties>')


def strip_app_props(path):
    """저장 후 docProps/app.xml 의 작성 프로그램 흔적(Application, AppVersion)을 비운다(zip 다시 쓰기)."""
    import os
    import zipfile
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename == 'docProps/app.xml':
                data = APP_XML.encode('utf-8')
            zout.writestr(it, data)
    os.replace(tmp, path)


def _plain_text(t):
    """검증 문구를 실무 표현으로: '독립 재계산' 은 '재계산', '(0 이어야 함)' 같은 설명 꼬리와 화살표는 뺀다."""
    if not isinstance(t, str):
        return t
    t = t.replace('독립 재계산', '재계산')
    t = re.sub(r'([\d.]+%) > ([\d.]+%)', r'\1(\2 초과)', t)
    t = re.sub(r'\s*\(?\s*(차이\s*)?0\s*이어야\s*함\s*\)?', '', t)
    t = re.sub(r'\s*(->|=>|→|—)\s*', ', ', t)
    return t


def _bs_dynamic(w, Ps, meta, form, bs_cells, H, dc, outs, ctx):
    """K-IFRS 재무상태표: 번호 없이 대분류(자산·부채·자본), 표시구분, 공시계정 순 들여쓰기."""
    L = form['bs_labels']
    nP = len(Ps)
    discs = []
    for P in Ps:
        for x in P['fs']['bs']:
            key = (x['sec'], x['disc'], bool(x.get('nci')))
            if key not in discs:
                discs.append(key)
    val = lambda P, key: next((x['amt'] for x in P['fs']['bs'] if (x['sec'], x['disc'], bool(x.get('nci'))) == key), 0)
    clsof = lambda d: meta['disc_cls'].get(d, {}).get('cls', '')
    # 모든 기간 0 인 줄은 숨긴다(현금 공시계정과 비지배지분 줄은 남김)
    discs = [k_ for k_ in discs if k_[2] or k_[1] == meta['cash_disc'] or any(val(P, k_) for P in Ps)]
    r = H + 1
    tot_rows = {}

    def leaf(r, label, k_, ind, bold=False, key=None):
        w.put(r, 1, label, indent=ind, bold=bold)
        for i, P in enumerate(Ps):
            x = ctx['nci_leaf'](i) if k_[2] else ctx['disc_x']('BS', i, [k_[1]])
            fput(w, r, dc.d(i), x, val(P, k_), '미완 공시: 재무상태표', num=True, bold=bold)
            bs_cells[(key or k_[1], i)] = f'{CL(dc.d(i))}{r}'
            outs.append((r, i, dc.d(i), ('disc', [k_[1]]), val(P, k_)))
    for sec in ('자산', '부채', '자본'):
        keys = [k_ for k_ in discs if k_[0] == sec]
        w.put(r, 1, sec, bold=True)
        r += 1
        sub_rows = []
        if sec in ('자산', '부채'):
            groups = []
            for k_ in keys:
                g = clsof(k_[1])
                if g not in groups:
                    groups.append(g)
            if any(clsof(k_[1]) for k_ in keys):
                for g in groups:
                    gkeys = [k_ for k_ in keys if clsof(k_[1]) == g]
                    w.put(r, 1, g or '기타' + sec, bold=True, indent=1)
                    gr = r
                    r += 1
                    s0 = r
                    for k_ in gkeys:
                        leaf(r, k_[1], k_, 2)
                        r += 1
                    for i in range(nP):
                        w.put(gr, dc.t(i), '=' + _sum(CL(dc.d(i)), s0, r - 1), num=True, bold=True)
                    sub_rows.append(gr)
            else:
                for k_ in keys:
                    leaf(r, k_[1], k_, 1)
                    sub_rows.append(r)
                    r += 1
        else:
            w.put(r, 1, L['owner'].strip(), bold=True, indent=1)
            gr = r
            r += 1
            s0 = r
            for k_ in [k_ for k_ in keys if not k_[2]]:
                leaf(r, k_[1], k_, 2)
                r += 1
            for i in range(nP):
                w.put(gr, dc.t(i), '=' + _sum(CL(dc.d(i)), s0, r - 1), num=True, bold=True)
                bs_cells[('지배소유주', i)] = f'{CL(dc.t(i))}{gr}'
            sub_rows.append(gr)
            for k_ in [k_ for k_ in keys if k_[2]]:
                leaf(r, k_[1], k_, 1, bold=True)
                for i in range(nP):
                    bs_cells[('NCI', i)] = f'{CL(dc.d(i))}{r}'
                sub_rows.append(r)
                r += 1
        w.put(r, 1, f'{sec}{L["total_suffix"]}', bold=True)
        for i, P in enumerate(Ps):
            w.put(r, dc.t(i), '=' + ('+'.join(f'{CL(dc.t(i))}{x}' for x in sub_rows) or '0'), num=True, bold=True,
                  exp=P['fs']['bs_tot'][sec])
            bs_cells[(f'{sec}총계', i)] = f'{CL(dc.t(i))}{r}'
            outs.append((r, i, dc.t(i), ('top', sec), P['fs']['bs_tot'][sec]))
        _rule(w.ws, r, 1, dc.ncol, top=True, dbl=sec == '자산')
        tot_rows[sec] = r
        r += 1
    w.put(r, 1, L['le_total'], bold=True)
    for i in range(nP):
        w.put(r, dc.t(i), f'={CL(dc.t(i))}{tot_rows["부채"]}+{CL(dc.t(i))}{tot_rows["자본"]}', num=True, bold=True)
    _rule(w.ws, r, 1, dc.ncol, top=True, dbl=True)
    r += 2
    w.put(r, 1, '대차차이')
    for i in range(nP):
        w.put(r, dc.t(i), f'={CL(dc.t(i))}{tot_rows["자산"]}-{CL(dc.t(i))}{r - 2}', num=True, fill=F_CHK, exp=0)


def _pl_dynamic(w, Ps, form, H, dc, outs, ctx):
    """K-IFRS 손익계산서: 번호 없이 분류 줄, 하위 공시계정 들여쓰기, 이익 단계 굵게."""
    L = form['pl_labels']
    nP = len(Ps)
    cls_order = []
    lines = []
    for P in Ps:
        for x in P['fs']['pl']:
            if x['cls'] not in cls_order:
                cls_order.append(x['cls'])
            if (x['cls'], x['disc']) not in lines:
                lines.append((x['cls'], x['disc']))
    from consol_fs import PL_ORDER, PL_EXPENSE
    # 모든 기간 0 인 줄은 숨긴다(줄이 하나도 남지 않는 분류도)
    lines = [(c, d) for c, d in lines if any(x['amt'] for P in Ps for x in P['fs']['pl'] if x['cls'] == c and x['disc'] == d)]
    cls_order = [c for c in cls_order if any(c == c2 for c2, _ in lines)]
    cls_order.sort(key=lambda c: PL_ORDER.index(c) if c in PL_ORDER else 99)
    # 법인세비용은 법인세비용차감전순이익 아래(양식 밖 분류도 그 위)
    tail = [c for c in form.get('pl_after_pbt', ['법인세비용']) if c in cls_order]
    cls_order = [c for c in cls_order if c not in tail] + tail
    r = H + 1
    cls_row = {}
    pbt_row = None
    amt = lambda P, c, d: next((x['amt'] for x in P['fs']['pl'] if x['cls'] == c and x['disc'] == d), 0)

    def subtotal(r, label, parts_of, exp_key, dbl=False):
        w.put(r, 1, label.strip(), bold=True)
        for i, P in enumerate(Ps):
            parts = [f'+{CL(dc.t(i))}{cls_row[c]}' if c not in PL_EXPENSE else f'-{CL(dc.t(i))}{cls_row[c]}' for c in parts_of if c in cls_row]
            w.put(r, dc.t(i), '=0' + ''.join(parts), num=True, bold=True, exp=P['fs']['pl_sub'][exp_key])
        _rule(w.ws, r, 1, dc.ncol, top=True, dbl=dbl)
        return r
    for cls in cls_order:
        if tail and cls == tail[0]:
            pbt_row = subtotal(r, L['pbt'], [c for c in cls_order if c not in tail], 'pbt')
            r += 1
        ls = [d for c, d in lines if c == cls]
        if cls in ls:
            # 분류와 같은 이름의 공시계정이 있으면 한 줄(판매비와관리비 아래 판매비와관리비 중복 방지). 염가매수차익 전용 줄
            w.put(r, 1, L.get('bargain', cls) if cls == '염가매수차익' else cls)
            for i, P in enumerate(Ps):
                v = sum(amt(P, cls, d) for d in ls)
                fput(w, r, dc.t(i), ctx['disc_x']('PL', i, ls), v, '미완 공시: 손익계산서', num=True)
                outs.append((r, i, dc.t(i), ('disc', ls), v))
            cls_row[cls] = r
            r += 1
        else:
            w.put(r, 1, cls)
            gr = r
            r += 1
            s0 = r
            for d in ls:
                w.put(r, 1, d, indent=1)
                for i, P in enumerate(Ps):
                    fput(w, r, dc.d(i), ctx['disc_x']('PL', i, [d]), amt(P, cls, d), '미완 공시: 손익계산서', num=True)
                    outs.append((r, i, dc.d(i), ('disc', [d]), amt(P, cls, d)))
                r += 1
            for i in range(nP):
                w.put(gr, dc.t(i), f'=SUM({CL(dc.d(i))}{s0}:{CL(dc.d(i))}{r - 1})', num=True)
            cls_row[cls] = gr
        if cls == '매출원가' or (cls == '매출액' and '매출원가' not in cls_order):
            subtotal(r, L['gross'], ('매출액', '매출원가'), 'gross')
            r += 1
        if cls == '판매비와관리비':
            subtotal(r, L['op'], ('매출액', '매출원가', '판매비와관리비'), 'op')
            r += 1
    if pbt_row is None:
        pbt_row = subtotal(r, L['pbt'], [c for c in cls_order if c not in tail], 'pbt')
        r += 1
    # 법인세비용은 위 순서에서 이미 행이 있으면 그 행을 쓰고 순이익은 아래
    w.put(r, 1, L['ni'].strip(), bold=True)
    ni_row = r
    for i, P in enumerate(Ps):
        tax = ''.join(f'-{CL(dc.t(i))}{cls_row[c]}' if c in PL_EXPENSE else f'+{CL(dc.t(i))}{cls_row[c]}' for c in tail if c in cls_row)
        w.put(r, dc.t(i), f'={CL(dc.t(i))}{pbt_row}{tax}', num=True, bold=True, exp=P['fs']['ni'])
        outs.append((r, i, dc.t(i), ('ni',), P['fs']['ni']))
    _rule(w.ws, r, 1, dc.ncol, top=True, dbl=True)
    r += 1
    lab, ind = _lab(L['own'])
    w.put(r, 1, lab, indent=ind)
    own_row = r
    nci_row = r + 1
    for i, P in enumerate(Ps):
        c_ = CL(dc.t(i))
        w.put(r, dc.t(i), f'={c_}{ni_row}-{c_}{nci_row}', num=True, exp=P['fs']['own_ni'])
    r += 1
    lab, ind = _lab(L['nci'])
    w.put(r, 1, lab, indent=ind)
    for i, P in enumerate(Ps):
        fput(w, r, dc.t(i), ctx['nci_ni'][i], P['fs']['nci_ni'], '미완 공시: 손익 귀속', blank0=False, num=True)
    r += 2
    w.put(r, 1, '귀속차이')
    for i in range(nP):
        c_ = CL(dc.t(i))
        w.put(r, dc.t(i), f'={c_}{ni_row}-{c_}{own_row}-{c_}{nci_row}', num=True, fill=F_CHK, exp=0)
    return ni_row, own_row, nci_row


DBL_KEYS = ('자산총계', '부채와자본총계', '당기순이익')
CHECK_LABEL = {'BS차이': '대차차이', 'PL차이': '귀속차이'}


def _norm(s):
    """과목명 비교용: 번호·공백·'연결' 접두·괄호 꼬리를 뗀다."""
    s = re.sub(r'^(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|\d+|\(\d+\))\.?\s*', '', str(s).strip())
    s = re.sub(r'\(.*\)$', '', s)
    return s[2:] if s.startswith('연결') else s


def _fixed(w, nodes, Ps, part, cells, H, dc, outs, ctx):
    """일반기업회계기준 고정 줄 양식(정책 양식 json 의 bs/pl 노드). 잎 줄은 내역 열, 구분·합계·차이는 합계 열.
    모든 기간 0 인 잎 줄은 숨기고, 같은 과목(지분법손익·지분법이익)은 한 줄로, 구분과 이름이 같은 잎 하나는 구분 줄로 합친다.
    반환: 노드 키 -> 행."""
    nP = len(Ps)
    # 잎: 그룹 -> [(표시 이름, [원래 이름들])], 금액 (그룹, 원래 이름, 기간)
    raw, amt = {}, {}
    for i, P in enumerate(Ps):
        for g, xs in P['fs']['form'][part]['leaves'].items():
            for d, a in xs:
                raw.setdefault(g, [])
                if d not in raw[g]:
                    raw[g].append(d)
                amt[(g, d, i)] = amt.get((g, d, i), 0) + a
    vis = {}
    for g, ds in raw.items():
        merged = []
        for d in ds:
            tgt = PL_ALIAS.get(d) if PL_ALIAS.get(d) in ds else d
            m = next((x for x in merged if x[0] == tgt), None)
            if m:
                m[1].append(d)
            else:
                merged.append((tgt, [d]))
        vis[g] = [(nm, ms) for nm, ms in merged if any(amt.get((g, d, i), 0) for d in ms for i in range(nP))]
    sumv = lambda g, ms, i: sum(amt.get((g, d, i), 0) for d in ms)
    # 1차: 행 배정(검증 노드는 맨 아래)
    r = H + 1
    rows, leaf_rows = {}, {}
    for n in nodes:
        if n['type'] == 'check':
            continue
        if n['type'] == 'head':
            rows[('head', n['label'])] = r
            r += 1
            continue
        rows[n['key']] = r
        r += 1
        if n['type'] == 'leaves':
            vs = vis.get(n['key'], [])
            if vs and not (len(vs) == 1 and _norm(vs[0][0]) == _norm(n['key'])):
                leaf_rows[n['key']] = []
                for nm, ms in vs:
                    leaf_rows[n['key']].append((nm, ms, r))
                    r += 1
    r += 1
    for n in nodes:
        if n['type'] == 'check':
            rows[n['key']] = r
            r += 1
    # 2차: 쓰기
    wp = 'BS' if part == 'bs' else 'PL'
    nci_key = next((n['key'] for n in nodes if n['type'] == 'value' and n.get('src') == 'nci_ni'), None)
    for n in nodes:
        t = n['type']
        if t == 'head':
            w.put(rows[('head', n['label'])], 1, n['label'], bold=True)
            continue
        rr = rows[n['key']]
        lab, ind = _lab(CHECK_LABEL.get(n['key'], '차이') if t == 'check' else n['label'])
        w.put(rr, 1, lab, bold=t != 'check' and not (t == 'value' and n['label'].startswith(' ')), indent=ind)
        for i, P in enumerate(Ps):
            fv = P['fs']['form'][part]
            col = CL(dc.t(i))
            dcol = CL(dc.d(i))
            ev = fv['vals'].get(n['key'], 0)
            if t == 'leaves':
                lr = leaf_rows.get(n['key'])
                if lr:
                    w.put(rr, dc.t(i), f'=SUM({dcol}{lr[0][2]}:{dcol}{lr[-1][2]})', num=True, bold=True, exp=ev)
                    for li, (nm, ms, lrr) in enumerate(lr, 1):
                        w.put(lrr, 1, f'{li}. {nm}', indent=ind + 1)
                        fput(w, lrr, dc.d(i), ctx['disc_x'](wp, i, ms), sumv(n['key'], ms, i), '미완 공시: 고정 양식 과목', num=True)
                        for d in ms:
                            cells[(d, i)] = f'{dcol}{lrr}'
                        outs.append((lrr, i, dc.d(i), ('disc', ms), sumv(n['key'], ms, i)))
                else:
                    ds = raw.get(n['key'], [])
                    fput(w, rr, dc.t(i), ctx['disc_x'](wp, i, ds) if ds else None, ev, '미완 공시: 고정 양식 과목', num=True, bold=True)
                    for d in ds:
                        cells[(d, i)] = f'{col}{rr}'
                    if ds:
                        outs.append((rr, i, dc.t(i), ('disc', ds), ev))
            elif t == 'value':
                src = n.get('src')
                if src == 'nci.close':
                    x = ctx['nci_leaf'](i)
                elif src == 'nci_ni':
                    x = ctx['nci_ni'][i]
                elif src == 'own_ni' and '당기순이익' in rows and nci_key:
                    x = X(f'{col}{rows["당기순이익"]}-{col}{rows[nci_key]}', ev)
                else:
                    x = None
                if x is None and not ev and src in ('nci.close', 'nci_ni') and not any(Q_['fs'].get('nci_ni') for Q_ in Ps) \
                        and not ctx['nci_leaf'](i):
                    x = X('0', 0)       # 비지배지분 없는 연결실체
                fput(w, rr, dc.t(i), x, ev, '미완 공시: 고정 양식 과목', blank0=False, num=True, bold=not n['label'].startswith(' '))
            elif t == 'sum':
                w.put(rr, dc.t(i), '=' + '+'.join(f'{col}{rows[k]}' for k in n['of']), num=True, bold=True, exp=ev)
            elif t in ('calc', 'check'):
                f = '=' + ''.join(f'{"+" if s > 0 else "-"}{col}{rows[k]}' for k, s in n['terms']).lstrip('+')
                w.put(rr, dc.t(i), f, num=True, bold=t != 'check', fill=F_CHK if t == 'check' else None, exp=0 if t == 'check' else ev)
            cells[(('grp', n['key']), i)] = f'{col}{rr}'
            if part == 'bs' and n['key'] in ('자산총계', '부채총계', '자본총계'):
                outs.append((rr, i, dc.t(i), ('top', n['key'][:2]), ev))
            if part == 'pl' and n['key'] == '당기순이익':
                outs.append((rr, i, dc.t(i), ('ni',), ev))
        if t == 'calc':
            _rule(w.ws, rr, 1, dc.ncol, top=True, dbl=n['key'] in DBL_KEYS)
        if n['key'] == '비지배지분':
            for i in range(nP):
                cells[('NCI', i)] = f'{CL(dc.t(i))}{rr}'
                outs.append((rr, i, dc.t(i), ('disc', ['비지배지분']), Ps[i]['fs']['form'][part]['vals'].get('비지배지분', 0)))
        if n['key'] == '자본총계':
            for i in range(nP):
                cells[('자본총계', i)] = f'{CL(dc.t(i))}{rr}'
    return rows
