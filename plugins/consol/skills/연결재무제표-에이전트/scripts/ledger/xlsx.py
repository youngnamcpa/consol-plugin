# -*- coding: utf-8 -*-
"""회계사 확인용 엑셀(하우스 스타일): 나눔바른고딕 11, 머리행 검은 바탕 흰 굵은 글씨, 금액 #,##0;[Red](#,##0);-,
날짜 yyyy-mm-dd, 눈금선 끔, 틀고정, 표 아래 차이 행. 확인 칸은 키인 노랑.

write_book(path, sheets)
  sheets: [dict(name, head, rows, money=(열 번호 0부터), dates=(), pct=(), keyin=(), review_col=None, review_values=(), check=None, widths=None)]
  rows 의 값이 '=' 로 시작하면 수식이고 '{r}' 는 그 행 번호로 바뀐다.
  check = dict(label='차이', col=라벨 열, sums={열: 수식 또는 None(합계)})  표 아래 검증행
"""
import datetime as dt
import os
import re
import zipfile
from decimal import Decimal

FONT = '나눔바른고딕'
NUM = '#,##0;[Red](#,##0);-'


def _letter(j):
    from openpyxl.utils import get_column_letter
    return get_column_letter(j + 1)


def _clean(v):
    if isinstance(v, str):
        v = v.replace('—', ' ').replace('→', ' ').replace('–', '-')
        return v
    if isinstance(v, Decimal):
        return float(v)
    if isinstance(v, (list, tuple, set)):
        return ', '.join(str(x) for x in v)
    if isinstance(v, dict):
        return ', '.join(f'{k} {x}' for k, x in v.items())
    return v


def write_book(path, sheets):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    thin = Side(style='thin', color='FFBFBFBF')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    f = Font(name=FONT, size=11)
    fb = Font(name=FONT, size=11, bold=True)
    fh = Font(name=FONT, size=11, bold=True, color='FFFFFFFF')
    hdr = PatternFill('solid', fgColor='FF000000')
    key = PatternFill('solid', fgColor='FFFFF2CC')
    rev = PatternFill('solid', fgColor='FFFFEB9C')
    chk = PatternFill('solid', fgColor='FFFFFF00')
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sp in sheets:
        ws = wb.create_sheet(sp['name'][:31])
        ws.sheet_view.showGridLines = False
        head = sp['head']
        money = set(sp.get('money') or ())
        dates = set(sp.get('dates') or ())
        pct = set(sp.get('pct') or ())
        keyin = set(sp.get('keyin') or ())
        for j, h in enumerate(head):
            c = ws.cell(1, j + 1, h)
            c.font, c.fill, c.border = fh, hdr, box
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        widths = [max(8, min(40, len(str(h)) * 2 + 2)) for h in head]
        r = 2
        for row in sp['rows']:
            for j, v in enumerate(row):
                v = _clean(v)
                if isinstance(v, str) and v.startswith('='):
                    v = v.replace('{r}', str(r))
                elif j in dates and isinstance(v, str) and re.fullmatch(r'\d{4}-\d{2}-\d{2}(T00:00(:00)?)?', v):
                    v = dt.date.fromisoformat(v[:10])
                elif isinstance(v, dt.datetime) and v.time() == dt.time(0):
                    v = v.date()
                c = ws.cell(r, j + 1, v)
                c.font, c.border = f, box
                if j in money:
                    c.number_format = NUM
                elif j in pct:
                    c.number_format = '0.0%'
                elif j in dates or isinstance(v, (dt.date, dt.datetime)):
                    c.number_format = 'yyyy-mm-dd'
                if j in keyin:
                    c.fill = key
                if sp.get('review_col') is not None and j == sp['review_col'] and v in sp.get('review_values', ()):
                    c.fill = rev
                if v is not None and not (isinstance(v, str) and v.startswith('=')):
                    widths[j] = max(widths[j], min(50, int(len(str(v)) * (1.8 if re.search(r'[가-힣]', str(v)) else 1.1)) + 2))
            r += 1
        last = r - 1
        ck = sp.get('check')
        if ck:
            r += 0
            lc = ws.cell(r, ck.get('col', 0) + 1, ck.get('label', '차이'))
            lc.font, lc.border = fb, box
            for j, fm in (ck.get('sums') or {}).items():
                col = _letter(j)
                v = fm if fm else (f'=SUM({col}2:{col}{last})' if last >= 2 else 0)
                c = ws.cell(r, j + 1, v)
                c.font, c.border, c.number_format, c.fill = fb, box, NUM, chk
        for j, w in enumerate(sp.get('widths') or widths):
            ws.column_dimensions[_letter(j)].width = w
        ws.freeze_panes = sp.get('freeze', 'A2')
    p = wb.properties
    p.creator, p.lastModifiedBy, p.title = '', '', None
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    _strip_app(path)
    return path


def _strip_app(path):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename == 'docProps/app.xml':
                data = re.sub(rb'<Application>.*?</Application>', b'<Application></Application>', data)
            zout.writestr(it, data)
    os.replace(tmp, path)


def read_marks(path, sheet, key_cols, mark_col='확인'):
    """확인용 엑셀에서 확인 칸이 채워진 행을 dict 로 읽는다."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet not in wb.sheetnames:
        return []
    it = wb[sheet].iter_rows(values_only=True)
    head = [str(h or '') for h in next(it)]
    out = []
    for r in it:
        d = {h: v for h, v in zip(head, r)}
        if d.get(mark_col) not in (None, ''):
            out.append(d)
    wb.close()
    return out
