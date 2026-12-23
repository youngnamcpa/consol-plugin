# -*- coding: utf-8 -*-
"""원천 파일 열기: xlsx(openpyxl 읽기 전용), xls·xlsb·html(consol_recalc: LibreOffice 또는 Windows Excel 로 xlsx 변환 후), csv·txt.

원천 폴더에는 아무것도 쓰지 않는다. 변환본은 호출하는 쪽이 준 임시 폴더에 원천 해시 이름으로 둔다.
Book.rows(sheet) 는 값 튜플을 한 줄씩 흘려 준다(전체를 메모리에 올리지 않는다).
"""
import csv
import io
import os
import sys
import tempfile

from .common import sha_file

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import consol_recalc  # noqa: E402


def sniff(path):
    with open(path, 'rb') as fh:
        head = fh.read(512)
    if head[:4] == b'PK\x03\x04':
        ext = os.path.splitext(path)[1].lower()
        return 'xlsb' if ext == '.xlsb' else 'xlsx'
    if head[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        return 'xls'
    low = head.lstrip().lower()
    if low.startswith(b'<') and (b'<html' in low or b'<table' in low or b'<?xml' in low):
        return 'html'
    return 'csv'


class ConvertError(Exception):
    pass


def convert(path, tmp):
    """xls·xlsb·html 을 xlsx 로 변환. 반환 변환본 경로. 같은 원천은 해시로 한 번만 변환."""
    if consol_recalc.backend()[0] is None:
        raise ConvertError(f'변환 엔진 없음({consol_recalc.backend()[1]})')
    os.makedirs(tmp, exist_ok=True)
    key = sha_file(path)[:16]
    out_dir = os.path.join(tmp, key)
    target = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + '.xlsx')
    if os.path.exists(target):
        return target
    os.makedirs(out_dir, exist_ok=True)
    try:
        made = consol_recalc.convert_to_xlsx(path, out_dir, profile_dir=os.path.join(tmp, 'lo_profile'))
    except consol_recalc.RecalcError as e:
        raise ConvertError(str(e)[:200])
    os.replace(made, target)
    return target


class Book:
    """시트 이름 목록과 줄 반복자."""

    def __init__(self, path, tmp=None):
        self.path = path
        self.kind = sniff(path)
        self.converted = None
        self._wb = None
        self._csv = None
        if self.kind in ('xls', 'xlsb', 'html'):
            self.converted = convert(path, tmp or tempfile.mkdtemp(prefix='ledger_conv_'))
            self._open_xlsx(self.converted)
        elif self.kind == 'xlsx':
            self._open_xlsx(path)
        else:
            self._csv = _read_csv(path)

    def _open_xlsx(self, p):
        import openpyxl
        self._wb = openpyxl.load_workbook(p, read_only=True, data_only=True)

    def sheets(self):
        if self._wb is not None:
            return list(self._wb.sheetnames)
        return ['csv']

    def rows(self, sheet):
        if self._wb is not None:
            for r in self._wb[sheet].iter_rows(values_only=True):
                yield tuple(r)
        else:
            for r in self._csv:
                yield tuple(r)

    def head(self, sheet, n=40):
        out = []
        for i, r in enumerate(self.rows(sheet)):
            if i >= n:
                break
            out.append(r)
        return out

    def close(self):
        if self._wb is not None:
            try:
                self._wb.close()
            except Exception:
                pass


def _read_csv(path):
    raw = open(path, 'rb').read()
    text = None
    for enc in ('utf-8-sig', 'cp949', 'euc-kr'):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw.decode('utf-8', errors='replace')
    first = text.splitlines()[:20]
    counts = {d: sum(line.count(d) for line in first) for d in ('\t', ',', ';', '|')}
    delim = max(counts, key=counts.get) if any(counts.values()) else ','
    return [[c if c != '' else None for c in row] for row in csv.reader(io.StringIO(text), delimiter=delim)]
